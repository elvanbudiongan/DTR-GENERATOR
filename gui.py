import tkinter as tk
from tkinter import filedialog
from tkinter import ttk
from tkinter import messagebox

from csv_handler import load_csv
from dtr_generator import DTRGenerator


class DTRApp:

    def __init__(self, root):

        self.root = root
        self.root.title('DTR Generator System')
        self.root.geometry('520x680')

        self.csv_file = None

        self.create_widgets()

    def create_widgets(self):

        tk.Label(self.root, text='Employee Name').pack(pady=5)
        self.name_entry = tk.Entry(self.root, width=45)
        self.name_entry.pack()

        tk.Label(self.root, text='Department').pack(pady=5)
        self.department_entry = tk.Entry(self.root, width=45)
        self.department_entry.pack()

        tk.Label(self.root, text='Age').pack(pady=5)
        self.age_entry = tk.Entry(self.root, width=45)
        self.age_entry.pack()

        tk.Label(self.root, text='Function').pack(pady=5)
        self.function_entry = tk.Entry(self.root, width=45)
        self.function_entry.pack()

        tk.Label(self.root, text='Supervisor Name (optional)').pack(pady=5)
        self.supervisor_name_entry = tk.Entry(self.root, width=45)
        self.supervisor_name_entry.pack()

        tk.Label(self.root, text='Supervisor Title (optional)').pack(pady=5)
        self.supervisor_title_entry = tk.Entry(self.root, width=45)
        self.supervisor_title_entry.pack()

        tk.Label(self.root, text='Month').pack(pady=5)
        self.month_var = tk.StringVar()
        month_choices = [str(i) for i in range(1, 13)]
        self.month_dropdown = ttk.Combobox(
            self.root,
            textvariable=self.month_var,
            values=month_choices,
            width=10
        )
        self.month_dropdown.pack()

        tk.Label(self.root, text='Year').pack(pady=5)
        self.year_entry = tk.Entry(self.root, width=20)
        self.year_entry.pack()

        tk.Label(self.root, text='Payroll Period').pack(pady=5)
        self.payroll_var = tk.StringVar(value='1-15')
        tk.Radiobutton(
            self.root, text='1-15',
            variable=self.payroll_var, value='1-15'
        ).pack()
        tk.Radiobutton(
            self.root, text='16-End of Month',
            variable=self.payroll_var, value='16-end'
        ).pack()

        tk.Label(
            self.root,
            text='CSV columns required:\ndate, morning_in, morning_out,\nafternoon_in, afternoon_out, accomplishment',
            fg='gray', font=('Arial', 8), justify='left'
        ).pack(pady=4)

        tk.Button(
            self.root, text='Upload CSV',
            command=self.upload_csv, width=20, height=2
        ).pack(pady=10)

        tk.Button(
            self.root, text='Generate DTR',
            command=self.generate_dtr, width=20, height=2
        ).pack(pady=5)

    def upload_csv(self):

        file_path = filedialog.askopenfilename(
            filetypes=[('CSV Files', '*.csv')]
        )

        if file_path:
            self.csv_file = file_path
            messagebox.showinfo('Success', 'CSV uploaded successfully.')

    def generate_dtr(self):

        try:

            if not self.csv_file:
                raise Exception('Please upload a CSV file.')

            dataframe = load_csv(self.csv_file)

            generator = DTRGenerator(
                employee_name=self.name_entry.get(),
                department=self.department_entry.get(),
                age=self.age_entry.get(),
                function_name=self.function_entry.get(),
                month=int(self.month_var.get()),
                year=int(self.year_entry.get()),
                payroll_period=self.payroll_var.get(),
                supervisor_name=self.supervisor_name_entry.get(),
                supervisor_title=self.supervisor_title_entry.get()
            )

            filename = generator.create_document(dataframe)

            messagebox.showinfo(
                'Success',
                f'DTR generated successfully.\n\nSaved to:\n{filename}'
            )

        except Exception as e:

            messagebox.showerror('Error', str(e))