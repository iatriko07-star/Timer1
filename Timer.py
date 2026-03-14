import tkinter as tk
from tkinter import messagebox
from datetime import datetime
from openpyxl import Workbook
import os

records = []

def check_in():
    name = entry_name.get()

    if name == "":
        messagebox.showwarning("Warning", "Δώσε όνομα εργαζομένου")
        return

    time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    records.append([name, time, "Check In"])

    listbox.insert(tk.END, f"{name} - {time} - IN")

def check_out():
    name = entry_name.get()

    if name == "":
        messagebox.showwarning("Warning", "Δώσε όνομα εργαζομένου")
        return

    time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    records.append([name, time, "Check Out"])

    listbox.insert(tk.END, f"{name} - {time} - OUT")

def export_excel():

    if len(records) == 0:
        messagebox.showinfo("Info","Δεν υπάρχουν δεδομένα")
        return

    wb = Workbook()
    ws = wb.active

    ws.append(["Employee", "DateTime", "Type"])

    for r in records:
        ws.append(r)

    filename = "timelogs.xlsx"
    wb.save(filename)

    messagebox.showinfo("Success", f"Τα δεδομένα αποθηκεύτηκαν στο {filename}")

root = tk.Tk()
root.title("Σύστημα Ωρομέτρησης")
root.geometry("400x350")

tk.Label(root, text="Όνομα εργαζομένου").pack()

entry_name = tk.Entry(root)
entry_name.pack(pady=5)

btn_in = tk.Button(root,text="Check In",command=check_in)
btn_in.pack(pady=5)

btn_out = tk.Button(root,text="Check Out",command=check_out)
btn_out.pack(pady=5)

btn_export = tk.Button(root,text="Export Excel",command=export_excel)
btn_export.pack(pady=10)

listbox = tk.Listbox(root,width=50)
listbox.pack(pady=10)

root.mainloop()
