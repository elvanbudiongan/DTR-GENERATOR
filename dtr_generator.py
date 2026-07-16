from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import datetime
import calendar
import os


def set_cell_border(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ('top', 'left', 'bottom', 'right'):
        border = OxmlElement(f'w:{side}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tcBorders.append(border)
    tcPr.append(tcBorders)


def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side, val in (('top', top), ('bottom', bottom), ('left', left), ('right', right)):
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), str(val))
        m.set(qn('w:type'), 'dxa')
        tcMar.append(m)
    tcPr.append(tcMar)


def set_cell_width(cell, width_dxa):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(width_dxa))
    tcW.set(qn('w:type'), 'dxa')
    tcPr.append(tcW)


def merge_cells_horizontal(row, start_col, end_col):
    """Merge cells from start_col to end_col in a row using gridSpan."""
    start_cell = row.cells[start_col]
    end_cell = row.cells[end_col]
    start_cell.merge(end_cell)
    return start_cell


def set_row_height(row, height_twips):
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement('w:trHeight')
    trHeight.set(qn('w:val'), str(height_twips))
    trPr.append(trHeight)


def cell_text(cell, text, bold=False, size=9, align=WD_PARAGRAPH_ALIGNMENT.LEFT):
    para = cell.paragraphs[0]
    para.alignment = align
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = 'Arial'
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def add_run(para, text, bold=False, underline=False, size=12):
    run = para.add_run(text)
    run.bold = bold
    run.underline = underline
    run.font.size = Pt(size)
    run.font.name = 'Arial'
    return run


class DTRGenerator:

    def __init__(self, employee_name, department, age, function_name,
                 month, year, payroll_period,
                 supervisor_name='', supervisor_title=''):

        self.employee_name = employee_name
        self.department = department
        self.age = age
        self.function_name = function_name
        self.month = month
        self.year = year
        self.payroll_period = payroll_period
        self.supervisor_name = supervisor_name
        self.supervisor_title = supervisor_title

    def get_date_range(self):
        if self.payroll_period == '1-15':
            return 1, 15
        last_day = calendar.monthrange(self.year, self.month)[1]
        return 16, last_day

    def generate_remarks(self, accomplishment):
        if str(accomplishment).strip() in ('', 'nan'):
            return 'NO ACCOMPLISHMENT'
        return 'ACCOMPLISHED'

    def create_document(self, dataframe):

        doc = Document()

        # ── Page setup: landscape letter ──────────────────────────────────────
        section = doc.sections[0]
        section.page_width  = Inches(8.5)
        section.page_height = Inches(11)
        section.left_margin   = Inches(0.5)
        section.right_margin  = Inches(0.5)
        section.top_margin    = Inches(0.5)
        section.bottom_margin = Inches(0.5)

        # ── Title ─────────────────────────────────────────────────────────────
        title_para = doc.add_paragraph()
        title_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        title_para.paragraph_format.space_before = Pt(0)
        title_para.paragraph_format.space_after  = Pt(4)
        add_run(title_para, 'DAILY TIME RECORD', bold=True, size=11)

        # ── NAME / AGE ────────────────────────────────────────────────────────
        p1 = doc.add_paragraph()
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after  = Pt(0)
        add_run(p1, 'NAME: ', size=10)
        add_run(p1, self.employee_name.ljust(30), underline=True, size=10)
        add_run(p1, '   AGE: ', size=10)
        add_run(p1, f' {self.age} ', underline=True, size=10)

        # ── DEPT / FUNCTION ───────────────────────────────────────────────────
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after  = Pt(0)
        add_run(p2, 'DEPT: ', size=10)
        add_run(p2, f' {self.department.ljust(20)}', underline=True, size=10)
        add_run(p2, '   FUNCTION: ', size=10)
        add_run(p2, self.function_name, underline=True, size=10)

        # ── Period ────────────────────────────────────────────────────────────
        month_name = calendar.month_name[self.month]
        start_day, end_day = self.get_date_range()

        p3 = doc.add_paragraph()
        p3.paragraph_format.space_before = Pt(4)
        p3.paragraph_format.space_after  = Pt(4)
        add_run(p3, f'FOR THE PERIOD OF {month_name} {start_day}\u2013{end_day}, {self.year}', size=10)

        # ── Main Table ────────────────────────────────────────────────────────
        # 7 cols: DATE | M-IN | M-OUT | A-IN | A-OUT | ACCOMPLISHMENT | REMARKS
        # widths in DXA (1440 = 1 inch). Portrait content width 7.5" = 10800 dxa
        COL = {
            'date':    800,
            'mIn':     975,
            'mOut':    975,
            'aIn':     975,
            'aOut':    975,
            'accomp': 4200,
            'remarks':1900,
        }
        col_widths = list(COL.values())  # 10800 total

        table = doc.add_table(rows=2, cols=7)
        table.style = 'Table Grid'

        # Set column widths on tblGrid
        tbl = table._tbl
        tblGrid = tbl.find(qn('w:tblGrid'))
        if tblGrid is None:
            tblGrid = OxmlElement('w:tblGrid')
            tbl.insert(0, tblGrid)
        else:
            for gc in tblGrid.findall(qn('w:gridCol')):
                tblGrid.remove(gc)
        for w in col_widths:
            gc = OxmlElement('w:gridCol')
            gc.set(qn('w:w'), str(w))
            tblGrid.append(gc)

        # Set overall table width
        tblPr = tbl.find(qn('w:tblPr'))
        if tblPr is None:
            tblPr = OxmlElement('w:tblPr')
            tbl.insert(0, tblPr)
        tblW = OxmlElement('w:tblW')
        tblW.set(qn('w:w'), str(sum(col_widths)))
        tblW.set(qn('w:type'), 'dxa')
        tblPr.append(tblW)

        # ── Header Row 1: DATE | MORNING(span2) | AFTERNOON(span2) | ACCOMP | REMARKS ──
        hdr1 = table.rows[0]
        set_row_height(hdr1, 360)

        # DATE cell (row 0, col 0)
        c = hdr1.cells[0]
        set_cell_width(c, COL['date'])
        set_cell_border(c)
        set_cell_margins(c)
        cell_text(c, 'DATE', bold=True, align=WD_PARAGRAPH_ALIGNMENT.CENTER)

        # MORNING spans cols 1-2
        morning_cell = hdr1.cells[1]
        morning_cell.merge(hdr1.cells[2])
        set_cell_width(morning_cell, COL['mIn'] + COL['mOut'])
        set_cell_border(morning_cell)
        set_cell_margins(morning_cell)
        cell_text(morning_cell, 'MORNING', bold=True, align=WD_PARAGRAPH_ALIGNMENT.CENTER)

        # AFTERNOON spans cols 3-4
        afternoon_cell = hdr1.cells[3]
        afternoon_cell.merge(hdr1.cells[4])
        set_cell_width(afternoon_cell, COL['aIn'] + COL['aOut'])
        set_cell_border(afternoon_cell)
        set_cell_margins(afternoon_cell)
        cell_text(afternoon_cell, 'AFTERNOON', bold=True, align=WD_PARAGRAPH_ALIGNMENT.CENTER)

        # ACCOMPLISHMENT col 5
        c = hdr1.cells[5]
        set_cell_width(c, COL['accomp'])
        set_cell_border(c)
        set_cell_margins(c)
        cell_text(c, 'DAILY ACCOMPLISHMENT', bold=True, align=WD_PARAGRAPH_ALIGNMENT.CENTER)

        # REMARKS col 6
        c = hdr1.cells[6]
        set_cell_width(c, COL['remarks'])
        set_cell_border(c)
        set_cell_margins(c)
        cell_text(c, 'REMARKS', bold=True, align=WD_PARAGRAPH_ALIGNMENT.CENTER)

        # ── Header Row 2: (empty DATE) | IN | OUT | IN | OUT | (empty) | (empty) ──
        hdr2 = table.rows[1]
        set_row_height(hdr2, 300)

        labels = ['', 'IN', 'OUT', 'IN', 'OUT', '', '']
        widths = col_widths
        for i, (label, w) in enumerate(zip(labels, widths)):
            c = hdr2.cells[i]
            set_cell_width(c, w)
            set_cell_border(c)
            set_cell_margins(c)
            cell_text(c, label, bold=True, align=WD_PARAGRAPH_ALIGNMENT.CENTER)

        # ── Data Rows ─────────────────────────────────────────────────────────
        for day in range(start_day, end_day + 1):
            current_date = datetime(self.year, self.month, day)
            weekday = current_date.weekday()

            row = table.add_row()
            set_row_height(row, 300)

            # DATE cell
            set_cell_width(row.cells[0], COL['date'])
            set_cell_border(row.cells[0])
            set_cell_margins(row.cells[0])
            cell_text(row.cells[0], str(day), align=WD_PARAGRAPH_ALIGNMENT.CENTER)

            if weekday in (5, 6):
                label = 'SATURDAY' if weekday == 5 else 'SUNDAY'
                # Leave time columns empty, put label in DAILY ACCOMPLISHMENT only
                for i, w in enumerate(col_widths[1:], start=1):
                    set_cell_width(row.cells[i], w)
                    set_cell_border(row.cells[i])
                    set_cell_margins(row.cells[i])
                cell_text(row.cells[5], label)
                continue

            matched = dataframe[
                dataframe['date'] == current_date.strftime('%Y-%m-%d')
            ]

            if matched.empty:
                # Leave time columns empty, put ABSENT in DAILY ACCOMPLISHMENT only
                for i, w in enumerate(col_widths[1:], start=1):
                    set_cell_width(row.cells[i], w)
                    set_cell_border(row.cells[i])
                    set_cell_margins(row.cells[i])
                cell_text(row.cells[5], 'ABSENT')
                continue

            data = matched.iloc[0]

            def clean(val):
                s = str(val).strip()
                return '' if s.lower() == 'nan' else s

            values = [
                clean(data['morning_in']),
                clean(data['morning_out']),
                clean(data['afternoon_in']),
                clean(data['afternoon_out']),
                clean(data['accomplishment']),
                self.generate_remarks(clean(data['accomplishment']))
            ]
            for i, (val, w) in enumerate(zip(values, col_widths[1:]), start=1):
                set_cell_width(row.cells[i], w)
                set_cell_border(row.cells[i])
                set_cell_margins(row.cells[i])
                cell_text(row.cells[i], val)

        # ── Footer ────────────────────────────────────────────────────────────
        def blank():
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after  = Pt(0)

        def line(text, bold=False):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after  = Pt(0)
            add_run(p, text, bold=bold, size=10)

        blank()
        line('I hereby certify that the above records are true and correct')
        blank()
        line('______________________')
        line("Employee\u2019s Signature")
        blank()
        line('I hereby certify that the above employee has rendered services on the date/s stated.')
        blank()

        if self.supervisor_name:
            line(self.supervisor_name, bold=True)
            line(self.supervisor_title, bold=True)
        else:
            line('______________________')
            line('Supervisor Signature / Name / Title')

        # ── Save ──────────────────────────────────────────────────────────────
        if not os.path.exists('outputs'):
            os.makedirs('outputs')

        filename = (
            f'outputs/DTR_{self.employee_name.replace(" ", "_")}_'
            f'{month_name}_{self.year}.docx'
        )
        doc.save(filename)
        return filename