import os
import tkinter as tk
from tkinter import filedialog, ttk, messagebox

from csv_handler import load_csv
from dtr_generator import DTRGenerator
from attendance_merger import merge_attendance


class DTRApp:

    def __init__(self, root):
        self.root = root
        self.root.title('DTR Generator System')
        self.root.geometry('540x860')
        self.root.resizable(False, True)

        self.csv_file        = None   # ready-to-use CSV path
        self.attendance_file = None
        self.scheduling_file = None

        self._build_ui()

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Scrollable canvas
        canvas = tk.Canvas(self.root, borderwidth=0, highlightthickness=0)
        sb = tk.Scrollbar(self.root, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        self.frame = tk.Frame(canvas, padx=20)
        self.frame.bind('<Configure>',
            lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0, 0), window=self.frame, anchor='nw')
        canvas.bind_all('<MouseWheel>',
            lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), 'units'))

        f = self.frame

        # ── Employee info ─────────────────────────────────────────────────────
        self._section(f, 'Employee Information')
        self.name_entry            = self._entry(f, 'Employee Name')
        self.department_entry      = self._entry(f, 'Department')
        self.age_entry             = self._entry(f, 'Age', width=20)
        self.function_entry        = self._entry(f, 'Function')
        self.supervisor_name_entry = self._entry(f, 'Supervisor Name (optional)')
        self.supervisor_title_entry= self._entry(f, 'Supervisor Title (optional)')

        # ── Period ────────────────────────────────────────────────────────────
        self._section(f, 'Period')

        tk.Label(f, text='Month').pack(anchor='w')
        self.month_var = tk.StringVar()
        ttk.Combobox(f, textvariable=self.month_var,
                     values=[str(i) for i in range(1, 13)], width=10).pack(anchor='w')

        self.year_entry = self._entry(f, 'Year', width=20)

        tk.Label(f, text='Payroll Period').pack(anchor='w', pady=(6, 0))
        self.payroll_var = tk.StringVar(value='1-15')
        pf = tk.Frame(f)
        pf.pack(anchor='w')
        tk.Radiobutton(pf, text='1 – 15',           variable=self.payroll_var, value='1-15').pack(side='left')
        tk.Radiobutton(pf, text='16 – End of Month', variable=self.payroll_var, value='16-end').pack(side='left', padx=10)

        # ── Combine Attendance Files ──────────────────────────────────────────
        self._section(f, 'Combine Attendance Files')

        tk.Label(f, text='Upload your biometric log (CSV or PDF) and scheduling XLSX.',
                 fg='gray', font=('Arial', 8)).pack(anchor='w', pady=(0, 6))

        # Attendance log
        af = tk.Frame(f)
        af.pack(fill='x', pady=3)
        tk.Button(af, text='Upload Attendance Log', width=22,
                  command=self._upload_attendance).pack(side='left')
        self.att_label = tk.Label(af, text='No file selected',
                                   fg='gray', font=('Arial', 8), wraplength=240, justify='left')
        self.att_label.pack(side='left', padx=8)

        # Scheduling xlsx
        sf = tk.Frame(f)
        sf.pack(fill='x', pady=3)
        tk.Button(sf, text='Upload Scheduling XLSX', width=22,
                  command=self._upload_scheduling).pack(side='left')
        self.sch_label = tk.Label(sf, text='No file selected',
                                   fg='gray', font=('Arial', 8), wraplength=240, justify='left')
        self.sch_label.pack(side='left', padx=8)

        # ── Primary action button ──────────────────────────────────────────
        self.combine_btn = tk.Button(
            f, text='⚙  Combine & Generate DTR',
            command=self._combine_and_generate,
            width=30, height=2,
            bg='#1565c0', fg='white', font=('Arial', 10, 'bold'),
            state='disabled', relief='flat', cursor='arrow'
        )
        self.combine_btn.pack(pady=(12, 2))

        self.combine_status = tk.Label(f, text='', fg='gray', font=('Arial', 8))
        self.combine_status.pack()

        # ── Divider ───────────────────────────────────────────────────────────
        div = tk.Frame(f, height=1, bg='#cccccc')
        div.pack(fill='x', pady=14)
        tk.Label(f, text='— or upload a ready-made CSV —',
                 fg='#999', font=('Arial', 8)).pack()

        # Manual CSV upload
        cf = tk.Frame(f)
        cf.pack(fill='x', pady=4)
        tk.Button(cf, text='Upload CSV', width=22,
                  command=self._upload_csv).pack(side='left')
        self.csv_label = tk.Label(cf, text='No file selected',
                                   fg='gray', font=('Arial', 8), wraplength=240, justify='left')
        self.csv_label.pack(side='left', padx=8)

        tk.Button(
            f, text='▶  Generate DTR from CSV',
            command=self._generate_from_csv,
            width=30, height=2,
            bg='#2e7d32', fg='white', font=('Arial', 10, 'bold'),
            relief='flat'
        ).pack(pady=(8, 16))

    # ── Helpers ───────────────────────────────────────────────────────────────

    def _section(self, parent, text):
        tk.Label(parent, text=text,
                 font=('Arial', 10, 'bold'), fg='#222',
                 pady=4).pack(anchor='w', pady=(14, 0))
        tk.Frame(parent, height=1, bg='#1565c0').pack(fill='x', pady=(0, 6))

    def _entry(self, parent, label, width=40):
        tk.Label(parent, text=label).pack(anchor='w', pady=(4, 0))
        e = tk.Entry(parent, width=width)
        e.pack(anchor='w')
        return e

    def _refresh_combine_btn(self):
        """Enable the Combine & Generate button only when both files are loaded."""
        if self.attendance_file and self.scheduling_file:
            self.combine_btn.config(
                state='normal',
                bg='#1565c0',
                cursor='hand2'
            )
        else:
            self.combine_btn.config(
                state='disabled',
                bg='#90a4ae',
                cursor='arrow'
            )

    # ── Upload handlers ───────────────────────────────────────────────────────

    def _upload_attendance(self):
        path = filedialog.askopenfilename(
            title='Select Attendance Log',
            filetypes=[('Attendance Files', '*.csv *.pdf'),
                       ('CSV', '*.csv'), ('PDF', '*.pdf')]
        )
        if path:
            self.attendance_file = path
            self.att_label.config(text=f'✔  {os.path.basename(path)}', fg='#2e7d32')
            self.combine_status.config(text='')
            self._refresh_combine_btn()

    def _upload_scheduling(self):
        path = filedialog.askopenfilename(
            title='Select Scheduling XLSX',
            filetypes=[('Excel Files', '*.xlsx *.xlsm')]
        )
        if path:
            self.scheduling_file = path
            self.sch_label.config(text=f'✔  {os.path.basename(path)}', fg='#2e7d32')
            self.combine_status.config(text='')
            self._refresh_combine_btn()

    def _upload_csv(self):
        path = filedialog.askopenfilename(
            title='Select DTR CSV',
            filetypes=[('CSV Files', '*.csv')]
        )
        if path:
            self.csv_file = path
            self.csv_label.config(text=f'✔  {os.path.basename(path)}', fg='#2e7d32')

    # ── Actions ───────────────────────────────────────────────────────────────

    def _validate_period(self):
        if not self.month_var.get():
            raise Exception('Please select a Month.')
        if not self.year_entry.get().strip():
            raise Exception('Please enter a Year.')
        return int(self.month_var.get()), int(self.year_entry.get().strip())

    def _build_generator(self, month, year):
        return DTRGenerator(
            employee_name    = self.name_entry.get(),
            department       = self.department_entry.get(),
            age              = self.age_entry.get(),
            function_name    = self.function_entry.get(),
            month            = month,
            year             = year,
            payroll_period   = self.payroll_var.get(),
            supervisor_name  = self.supervisor_name_entry.get(),
            supervisor_title = self.supervisor_title_entry.get()
        )

    def _combine_and_generate(self):
        """Merge attendance + xlsx, then immediately generate the DTR docx."""
        try:
            month, year = self._validate_period()

            self.combine_status.config(text='Combining files…', fg='gray')
            self.root.update_idletasks()

            csv_path = merge_attendance(
                attendance_path=self.attendance_file,
                xlsx_path=self.scheduling_file,
                month=month,
                year=year,
                payroll_period=self.payroll_var.get()
            )

            self.combine_status.config(
                text=f'✔ Combined: {os.path.basename(csv_path)}', fg='#2e7d32')
            self.root.update_idletasks()

            dataframe = load_csv(csv_path)
            filename  = self._build_generator(month, year).create_document(dataframe)

            messagebox.showinfo(
                'DTR Generated',
                f'DTR generated successfully!\n\nSaved to:\n{filename}'
            )
            self.combine_status.config(
                text=f'✔ Done — {os.path.basename(filename)}', fg='#1565c0')

        except Exception as e:
            self.combine_status.config(text='', fg='gray')
            messagebox.showerror('Error', str(e))

    def _generate_from_csv(self):
        """Generate DTR directly from a manually uploaded CSV."""
        try:
            if not self.csv_file:
                raise Exception('Please upload a CSV file first.')
            month, year = self._validate_period()
            dataframe   = load_csv(self.csv_file)
            filename    = self._build_generator(month, year).create_document(dataframe)
            messagebox.showinfo(
                'DTR Generated',
                f'DTR generated successfully!\n\nSaved to:\n{filename}'
            )
        except Exception as e:
            messagebox.showerror('Error', str(e))