# Student Registration System
# Python + Tkinter + OpenPyXL

import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
import os

FILE = "students.xlsx"
FIELDS = ["Name", "Roll No", "Age", "Course", "Contact"]

# Create Excel file if it does not exist
if not os.path.exists(FILE):
    wb = Workbook()
    ws = wb.active
    ws.append(FIELDS)
    wb.save(FILE)

def show_records():
    for row in table.get_children():
        table.delete(row)

    ws = load_workbook(FILE).active
    for record in ws.iter_rows(min_row=2, values_only=True):
        table.insert("", "end", values=record)

def clear_fields():
    for box in entries:
        box.delete(0, tk.END)

def get_data():
    data = [box.get().strip() for box in entries]
    if not all(data):
        messagebox.showwarning("Warning", "Please fill all fields.")
        return None
    return data

def add_record():
    data = get_data()
    if data:
        wb = load_workbook(FILE)
        wb.active.append(data)
        wb.save(FILE)
        show_records()
        clear_fields()
        messagebox.showinfo("Success", "Record added.")

def select_record(event):
    selected = table.focus()
    if selected:
        clear_fields()
        for box, value in zip(entries, table.item(selected, "values")):
            box.insert(0, value)

def update_record():
    selected = table.focus()
    data = get_data()
    if not selected or not data:
        messagebox.showwarning("Warning", "Select a record and fill all fields.")
        return

    old_roll = table.item(selected, "values")[1]
    wb = load_workbook(FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if str(row[1].value) == str(old_roll):
            for cell, value in zip(row, data):
                cell.value = value
            break
    wb.save(FILE)
    show_records()
    clear_fields()
    messagebox.showinfo("Success", "Record updated.")

def delete_record():
    selected = table.focus()
    if not selected:
        messagebox.showwarning("Warning", "Select a record first.")
        return

    roll = table.item(selected, "values")[1]
    wb = load_workbook(FILE)
    ws = wb.active
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 2).value) == str(roll):
            ws.delete_rows(row)
            break
    wb.save(FILE)
    show_records()
    clear_fields()

def search_record():
    word = search_box.get().lower()
    for row in table.get_children():
        table.delete(row)

    ws = load_workbook(FILE).active
    for record in ws.iter_rows(min_row=2, values_only=True):
        if any(word in str(value).lower() for value in record):
            table.insert("", "end", values=record)

# Main window
root = tk.Tk()
root.title("Student Registration System")
root.geometry("800x550")

tk.Label(root, text="STUDENT REGISTRATION SYSTEM",
         font=("Arial", 18, "bold")).pack(pady=10)

form = tk.Frame(root)
form.pack()

entries = []
for i, field in enumerate(FIELDS):
    tk.Label(form, text=field).grid(row=i, column=0, padx=8, pady=4, sticky="w")
    box = tk.Entry(form, width=30)
    box.grid(row=i, column=1, padx=8, pady=4)
    entries.append(box)

buttons = tk.Frame(root)
buttons.pack(pady=8)

tk.Button(buttons, text="Add", width=10, command=add_record).pack(side="left", padx=4)
tk.Button(buttons, text="Update", width=10, command=update_record).pack(side="left", padx=4)
tk.Button(buttons, text="Delete", width=10, command=delete_record).pack(side="left", padx=4)
tk.Button(buttons, text="Clear", width=10, command=clear_fields).pack(side="left", padx=4)

search_frame = tk.Frame(root)
search_frame.pack(pady=5)

tk.Label(search_frame, text="Search:").pack(side="left")
search_box = tk.Entry(search_frame, width=25)
search_box.pack(side="left", padx=5)
tk.Button(search_frame, text="Search", command=search_record).pack(side="left")
tk.Button(search_frame, text="View All", command=show_records).pack(side="left", padx=5)

table = ttk.Treeview(root, columns=FIELDS, show="headings", height=9)
for field in FIELDS:
    table.heading(field, text=field)
    table.column(field, width=140)
table.pack(fill="both", expand=True, padx=10, pady=10)
table.bind("<<TreeviewSelect>>", select_record)

show_records()
root.mainloop()