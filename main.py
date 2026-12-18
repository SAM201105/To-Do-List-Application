import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook

EXCEL_FILE = Path(__file__).with_name("tasks.xlsx")
HEADERS = ["Task Name", "Date", "Priority", "Status"]


def ensure_excel_file():
    """Create the Excel file with column headings if it does not exist."""
    if not EXCEL_FILE.exists():
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Tasks"
        sheet.append(HEADERS)
        workbook.save(EXCEL_FILE)


def read_tasks():
    ensure_excel_file()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook["Tasks"]
    return [
        list(row)
        for row in sheet.iter_rows(min_row=2, values_only=True)
        if any(value is not None for value in row)
    ]


def save_tasks(tasks):
    """Save all tasks to the Excel workbook."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Tasks"
    sheet.append(HEADERS)
    for task in tasks:
        sheet.append(task)
    workbook.save(EXCEL_FILE)


class ToDoApp:
    def __init__(self, root):
        self.root = root
        self.root.title("To-Do List Application")
        self.root.geometry("1000x620")
        self.root.minsize(850, 550)
        self.root.configure(bg="#eef2f7")
        self.selected_task_name = None

        self.build_ui()
        self.load_table()

    def build_ui(self):
        tk.Label(
            self.root,
            text="TO-DO LIST APPLICATION",
            font=("Arial", 22, "bold"),
            bg="#173b65",
            fg="white",
            pady=16
        ).pack(fill="x")

        form = tk.LabelFrame(
            self.root,
            text="Task Details",
            font=("Arial", 12, "bold"),
            bg="white",
            padx=18,
            pady=15
        )
        form.pack(fill="x", padx=20, pady=(18, 10))

        tk.Label(form, text="Task Name:", font=("Arial", 11), bg="white").grid(
            row=0, column=0, sticky="w", padx=6, pady=9
        )
        self.task_entry = tk.Entry(form, font=("Arial", 11), width=30, relief="solid", bd=1)
        self.task_entry.grid(row=0, column=1, sticky="ew", padx=(0, 22), pady=9, ipady=5)

        tk.Label(form, text="Date (YYYY-MM-DD):", font=("Arial", 11), bg="white").grid(
            row=0, column=2, sticky="w", padx=6, pady=9
        )
        self.date_entry = tk.Entry(form, font=("Arial", 11), width=22, relief="solid", bd=1)
        self.date_entry.grid(row=0, column=3, sticky="ew", padx=(0, 8), pady=9, ipady=5)
        self.date_entry.insert(0, datetime.today().strftime("%Y-%m-%d"))

        tk.Label(form, text="Priority:", font=("Arial", 11), bg="white").grid(
            row=1, column=0, sticky="w", padx=6, pady=9
        )
        self.priority_box = ttk.Combobox(
            form, values=["Low", "Medium", "High"], state="readonly",
            font=("Arial", 11), width=27
        )
        self.priority_box.grid(row=1, column=1, sticky="ew", padx=(0, 22), pady=9, ipady=3)
        self.priority_box.set("Medium")

        tk.Label(form, text="Status:", font=("Arial", 11), bg="white").grid(
            row=1, column=2, sticky="w", padx=6, pady=9
        )
        self.status_box = ttk.Combobox(
            form, values=["Pending", "In Progress", "Completed"],
            state="readonly", font=("Arial", 11), width=20
        )
        self.status_box.grid(row=1, column=3, sticky="ew", padx=(0, 8), pady=9, ipady=3)
        self.status_box.set("Pending")

        form.grid_columnconfigure(1, weight=1)
        form.grid_columnconfigure(3, weight=1)

        button_frame = tk.Frame(self.root, bg="#eef2f7")
        button_frame.pack(fill="x", padx=20, pady=8)

        buttons = [
            ("Add Task", self.add_task, "#218838"),
            ("Update Task", self.update_task, "#007bff"),
            ("Delete Task", self.delete_task, "#dc3545"),
            ("Clear Fields", self.clear_fields, "#6c757d"),
            ("Show All", self.show_all, "#6f42c1"),
        ]
        for text, command, color in buttons:
            tk.Button(
                button_frame, text=text, command=command,
                bg=color, fg="white", font=("Arial", 10, "bold"),
                relief="flat", padx=14, pady=9, cursor="hand2"
            ).pack(side="left", padx=5)

        search_frame = tk.Frame(self.root, bg="#eef2f7")
        search_frame.pack(fill="x", padx=25, pady=(8, 5))
        tk.Label(
            search_frame, text="Search Task:", font=("Arial", 11, "bold"),
            bg="#eef2f7"
        ).pack(side="left")
        self.search_entry = tk.Entry(search_frame, font=("Arial", 11), width=30)
        self.search_entry.pack(side="left", padx=10, ipady=4)
        tk.Button(
            search_frame, text="Search", command=self.search_task,
            bg="#173b65", fg="white", font=("Arial", 10, "bold"),
            padx=15, pady=6, relief="flat"
        ).pack(side="left")
        tk.Button(
            search_frame, text="Reset", command=self.show_all,
            bg="#495057", fg="white", font=("Arial", 10, "bold"),
            padx=15, pady=6, relief="flat"
        ).pack(side="left", padx=7)

        table_frame = tk.Frame(self.root, bg="white")
        table_frame.pack(fill="both", expand=True, padx=20, pady=(8, 18))

        columns = ("Task Name", "Date", "Priority", "Status")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        widths = {"Task Name": 360, "Date": 180, "Priority": 150, "Status": 180}
        for column in columns:
            self.tree.heading(column, text=column)
            self.tree.column(column, anchor="center", width=widths[column])
        self.tree.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(
            table_frame, orient="vertical", command=self.tree.yview
        )
        scrollbar.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.bind("<<TreeviewSelect>>", self.on_row_select)

        tk.Label(
            self.root,
            text="Tasks are automatically saved in tasks.xlsx",
            font=("Arial", 9), bg="#eef2f7", fg="#4b5563"
        ).pack(pady=(0, 8))

    def get_form_data(self):
        task_name = self.task_entry.get().strip()
        task_date = self.date_entry.get().strip()
        priority = self.priority_box.get().strip()
        status = self.status_box.get().strip()

        if not all([task_name, task_date, priority, status]):
            messagebox.showwarning("Missing Information", "Please fill in all fields.")
            return None

        try:
            datetime.strptime(task_date, "%Y-%m-%d")
        except ValueError:
            messagebox.showwarning(
                "Invalid Date", "Enter the date in YYYY-MM-DD format, for example 2026-12-15."
            )
            return None

        return [task_name, task_date, priority, status]

    def load_table(self, tasks=None):
        for item in self.tree.get_children():
            self.tree.delete(item)
        if tasks is None:
            tasks = read_tasks()
        for task in tasks:
            self.tree.insert("", "end", values=task)

    def add_task(self):
        task = self.get_form_data()
        if task is None:
            return

        tasks = read_tasks()
        if any(str(row[0]).casefold() == task[0].casefold() for row in tasks):
            messagebox.showerror("Duplicate Task", "A task with this name already exists.")
            return

        tasks.append(task)
        save_tasks(tasks)
        self.load_table()
        self.clear_fields()
        messagebox.showinfo("Success", "Task added successfully.")

    def update_task(self):
        if self.selected_task_name is None:
            messagebox.showwarning("Select Task", "Please select a task from the table first.")
            return

        task = self.get_form_data()
        if task is None:
            return

        tasks = read_tasks()
        if any(
            str(row[0]).casefold() == task[0].casefold()
            and str(row[0]).casefold() != self.selected_task_name.casefold()
            for row in tasks
        ):
            messagebox.showerror("Duplicate Task", "Another task already has this name.")
            return

        for index, row in enumerate(tasks):
            if str(row[0]).casefold() == self.selected_task_name.casefold():
                tasks[index] = task
                break

        save_tasks(tasks)
        self.load_table()
        self.clear_fields()
        messagebox.showinfo("Success", "Task updated successfully.")

    def delete_task(self):
        if self.selected_task_name is None:
            messagebox.showwarning("Select Task", "Please select a task from the table first.")
            return

        confirm = messagebox.askyesno(
            "Confirm Delete", "Are you sure you want to delete this task?"
        )
        if not confirm:
            return

        tasks = [
            row for row in read_tasks()
            if str(row[0]).casefold() != self.selected_task_name.casefold()
        ]
        save_tasks(tasks)
        self.load_table()
        self.clear_fields()
        messagebox.showinfo("Success", "Task deleted successfully.")

    def search_task(self):
        query = self.search_entry.get().strip().casefold()
        if not query:
            messagebox.showwarning("Search", "Enter a task name to search.")
            return

        matches = [
            row for row in read_tasks()
            if query in str(row[0]).casefold()
        ]
        self.load_table(matches)
        if not matches:
            messagebox.showinfo("Not Found", "No matching task found.")

    def show_all(self):
        self.search_entry.delete(0, tk.END)
        self.load_table()
        self.clear_fields()

    def on_row_select(self, _event):
        selected = self.tree.selection()
        if not selected:
            return
        values = self.tree.item(selected[0], "values")
        self.selected_task_name = str(values[0])

        self.task_entry.delete(0, tk.END)
        self.task_entry.insert(0, values[0])
        self.date_entry.delete(0, tk.END)
        self.date_entry.insert(0, values[1])
        self.priority_box.set(values[2])
        self.status_box.set(values[3])

    def clear_fields(self):
        self.task_entry.delete(0, tk.END)
        self.date_entry.delete(0, tk.END)
        self.date_entry.insert(0, datetime.today().strftime("%Y-%m-%d"))
        self.priority_box.set("Medium")
        self.status_box.set("Pending")
        self.selected_task_name = None
        for item in self.tree.selection():
            self.tree.selection_remove(item)


if __name__ == "__main__":
    ensure_excel_file()
    root = tk.Tk()
    app = ToDoApp(root)
    root.mainloop()
