"""
attendance_merger.py
--------------------
Merges an attendance log (CSV or PDF) with a scheduling/accomplishment XLSX
and produces a combined CSV ready for the DTR Generator.

Rules applied (matching our established logic):
  checkIn              → morning_in   (first of the day)
  breakOut             → morning_out  (first of the day)
  breakIn              → afternoon_in (first of the day)
  checkOut/overtimeOut → afternoon_out (LAST of the day)
"""

import csv
import os
import calendar
import tempfile
from datetime import datetime, date
from collections import defaultdict

import openpyxl


# ── Time helpers ──────────────────────────────────────────────────────────────

def _parse_time(time_str):
    """Parse a time string in either 12-hour (AM/PM) or 24-hour format."""
    time_str = time_str.strip()
    for fmt in ('%I:%M:%S %p', '%H:%M:%S', '%I:%M %p', '%H:%M'):
        try:
            return datetime.strptime(time_str, fmt).time()
        except ValueError:
            continue
    raise ValueError(f"Unrecognised time format: {time_str!r}")


def _fmt_time(t):
    """Format a time object as '7:30 AM' (no leading zero on hour)."""
    if t is None:
        return ''
    return t.strftime('%I:%M %p').lstrip('0')


# ── Attendance parsers ────────────────────────────────────────────────────────

def _parse_attendance_csv(file_path):
    """
    Parse a biometric attendance CSV.

    Expected columns (case-insensitive, BOM-safe):
        sName, Date, Time, AttendanceStatus

    Date format: DD/MM/YYYY
    """
    by_date = defaultdict(list)
    with open(file_path, encoding='utf-8-sig') as f:
        reader = csv.DictReader(f)
        # Normalise column names
        reader.fieldnames = [c.strip() for c in reader.fieldnames]
        for row in reader:
            date_str = row.get('Date', '').strip()
            time_str = row.get('Time', '').strip()
            status   = row.get('AttendanceStatus', '').strip()
            if not date_str or not status:
                continue
            try:
                d = datetime.strptime(date_str, '%d/%m/%Y').date()
                t = _parse_time(time_str)
            except ValueError:
                continue
            by_date[d].append((t, status))
    return by_date


def _parse_attendance_pdf(file_path):
    """
    Parse a biometric attendance PDF (text-based, space-separated rows).

    Expected row format:
        <Name parts...>  DD/MM/YYYY  HH:MM:SS  <status>
    """
    try:
        import pdfplumber
    except ImportError:
        raise ImportError(
            "pdfplumber is required to read PDF attendance logs.\n"
            "Install it with:  pip install pdfplumber"
        )

    by_date = defaultdict(list)
    valid_statuses = {
        'checkIn', 'checkOut', 'breakIn', 'breakOut',
        'overtimeIn', 'overtimeOut'
    }
    with pdfplumber.open(file_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ''
            for line in text.split('\n'):
                parts = line.split()
                if len(parts) < 4:
                    continue
                status   = parts[-1]
                time_str = parts[-2]
                date_str = parts[-3]
                if status not in valid_statuses:
                    continue
                try:
                    d = datetime.strptime(date_str, '%d/%m/%Y').date()
                    t = datetime.strptime(time_str, '%H:%M:%S').time()
                except ValueError:
                    continue
                by_date[d].append((t, status))
    return by_date


def _build_dtr_times(by_date):
    """
    Convert raw (time, status) lists per day into DTR time strings.
    Returns dict: date -> {morning_in, morning_out, afternoon_in, afternoon_out}
    """
    dtr = {}
    for d, entries in by_date.items():
        checkins  = sorted(t for t, s in entries if s == 'checkIn')
        breakouts = sorted(t for t, s in entries if s == 'breakOut')
        breakins  = sorted(t for t, s in entries if s == 'breakIn')
        checkouts = sorted(t for t, s in entries if s in ('checkOut', 'overtimeOut'))

        dtr[d] = {
            'morning_in':    _fmt_time(checkins[0]   if checkins   else None),
            'morning_out':   _fmt_time(breakouts[0]  if breakouts  else None),
            'afternoon_in':  _fmt_time(breakins[0]   if breakins   else None),
            'afternoon_out': _fmt_time(checkouts[-1] if checkouts  else None),
        }
    return dtr


# ── XLSX accomplishment parser ────────────────────────────────────────────────

def _parse_xlsx_accomplishments(file_path):
    """
    Parse the scheduling/accomplishment XLSX.

    Expects Sheet1 with columns: Date (col A), Accomplishment (col B).
    Header row is skipped (min_row=2).
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb['Sheet1']
    accomplishments = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        # openpyxl returns datetime objects for date cells
        d = row[0].date() if hasattr(row[0], 'date') else row[0]
        accomplishments[d] = row[1] or ''
    return accomplishments


# ── Main merge function ───────────────────────────────────────────────────────

def merge_attendance(
    attendance_path,
    xlsx_path,
    month,
    year,
    payroll_period,      # '1-15' or '16-end'
    output_path=None
):
    """
    Merge attendance log + scheduling xlsx into a DTR-ready CSV.

    Parameters
    ----------
    attendance_path : str   Path to CSV or PDF attendance log
    xlsx_path       : str   Path to scheduling/accomplishment XLSX
    month           : int   Target month (1-12)
    year            : int   Target year
    payroll_period  : str   '1-15' or '16-end'
    output_path     : str   Where to save the CSV (auto-generated if None)

    Returns
    -------
    str  Path of the saved CSV file
    """
    # Determine date range
    if payroll_period == '1-15':
        start_day, end_day = 1, 15
    else:
        last_day = calendar.monthrange(year, month)[1]
        start_day, end_day = 16, last_day

    start_date = date(year, month, start_day)
    end_date   = date(year, month, end_day)

    # Parse attendance log
    ext = os.path.splitext(attendance_path)[1].lower()
    if ext == '.pdf':
        by_date = _parse_attendance_pdf(attendance_path)
    elif ext == '.csv':
        by_date = _parse_attendance_csv(attendance_path)
    else:
        raise ValueError(f"Unsupported attendance file type: {ext!r}\n"
                         "Please upload a .csv or .pdf file.")

    dtr_times     = _build_dtr_times(by_date)
    accomplishments = _parse_xlsx_accomplishments(xlsx_path)

    # Collect all dates in range (from either source)
    all_dates = sorted(
        d for d in set(list(dtr_times.keys()) + list(accomplishments.keys()))
        if start_date <= d <= end_date
    )

    # Output path
    if output_path is None:
        month_name = calendar.month_name[month]
        period_tag = f"{start_day}-{end_day}"
        os.makedirs('outputs', exist_ok=True)
        output_path = os.path.join(
            'outputs',
            f'DTR_combined_{month_name}_{period_tag}_{year}.csv'
        )

    with open(output_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow([
            'date', 'morning_in', 'morning_out',
            'afternoon_in', 'afternoon_out', 'accomplishment'
        ])
        for d in all_dates:
            times = dtr_times.get(d, {
                'morning_in': '', 'morning_out': '',
                'afternoon_in': '', 'afternoon_out': ''
            })
            acc = accomplishments.get(d, '')
            writer.writerow([
                f"{d.month}/{d.day}/{d.year}",
                times['morning_in'],
                times['morning_out'],
                times['afternoon_in'],
                times['afternoon_out'],
                acc
            ])

    return output_path
