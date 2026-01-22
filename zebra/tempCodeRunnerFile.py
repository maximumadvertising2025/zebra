import pandas as pd
import win32print
import tkinter as tk
from tkinter import filedialog, messagebox

# ==============================
# PRINTER NAME (exact match)
# ==============================
PRINTER_NAME = "ZDesigner ZT231-203dpi ZPL"

selected_file = ""

# ==============================
# SELECT EXCEL FILE
# ==============================
def select_excel():
    global selected_file
    selected_file = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel Files", "*.xlsx")]
    )
    if selected_file:
        file_label.config(text=selected_file)

# ==============================
# PRINT LABELS
# ==============================
def print_labels():
    if not selected_file:
        messagebox.showerror("Error", "Please select an Excel file first")
        return

    try:
        df = pd.read_excel(selected_file)

        printer = win32print.OpenPrinter(PRINTER_NAME)
        win32print.StartDocPrinter(printer, 1, ("ZT231 Labels", "", "RAW"))
        win32print.StartPagePrinter(printer)

        for _, row in df.iterrows():
            price = row["Price"]
            item_no = row["Item No."]
            name = row["Name of Item"]

            zpl = f"""
^XA
^PW400
^LL200

^CF0,28

^FO0,20^FB400,1,0,C^FD{price} - {item_no}^FS
^FO0,50^FB400,1,0,C^FD{name}^FS

^FO20,100^GB360,0,2^FS

^FO0,120^FB400,1,0,C^FD{price} - {item_no}^FS
^FO0,150^FB400,1,0,C^FD{name}^FS

^XZ
"""
            win32print.WritePrinter(printer, zpl.encode())

        win32print.EndPagePrinter(printer)
        win32print.EndDocPrinter(printer)
        win32print.ClosePrinter(printer)

        messagebox.showinfo("Success", "Labels printed successfully")

    except Exception as e:
        messagebox.showerror("Error", str(e))

# ==============================
# UI DESIGN
# ==============================
root = tk.Tk()
root.title("Zebra Label Printer")
root.geometry("520x220")
root.resizable(False, False)

tk.Label(root, text="Zebra ZT231 Label Printing", font=("Arial", 14, "bold")).pack(pady=10)

tk.Button(
    root,
    text="Select Excel File",
    width=25,
    command=select_excel
).pack(pady=5)

file_label = tk.Label(root, text="No file selected", fg="blue", wraplength=480)
file_label.pack(pady=5)

tk.Button(
    root,
    text="PRINT LABELS",
    width=25,
    height=2,
    bg="green",
    fg="white",
    command=print_labels
).pack(pady=15)

root.mainloop()
