# import tkinter as tk
# from tkinter import filedialog, messagebox
# from pdf2docx import Converter
# import os

# def convert_pdf_to_docx():
#     # Ask for PDF file
#     pdf_file = filedialog.askopenfilename(
#         title="Select PDF file",
#         filetypes=[("PDF files", "*.pdf")]
#     )
#     if not pdf_file:
#         return

#     # Ask where to save DOCX
#     save_path = filedialog.asksaveasfilename(
#         defaultextension=".docx",
#         filetypes=[("Word Document", "*.docx")],
#         initialfile=os.path.splitext(os.path.basename(pdf_file))[0] + ".docx"
#     )
#     if not save_path:
#         return

#     try:
#         cv = Converter(pdf_file)
#         cv.convert(save_path, start=0, end=None)
#         cv.close()
#         messagebox.showinfo("Success", f"✅ Converted!\nSaved at:\n{save_path}")
#     except Exception as e:
#         messagebox.showerror("Error", f"❌ Conversion failed:\n{e}")

# # GUI Setup
# root = tk.Tk()
# root.title("PDF to Word Converter")
# root.geometry("300x150")

# label = tk.Label(root, text="Convert PDF → Word", font=("Arial", 14))
# label.pack(pady=20)

# btn = tk.Button(root, text="Select PDF & Convert", command=convert_pdf_to_docx, bg="#4CAF50", fg="white", padx=10, pady=5)
# btn.pack()

# root.mainloop()


import tkinter as tk
from tkinter import filedialog, messagebox
from pdf2docx import Converter
import openpyxl
from docx import Document
import os

def convert_pdf_to_doc():
    pdf_file = filedialog.askopenfilename(
        title="Select PDF file",
        filetypes=[("PDF files", "*.pdf")]
    )
    if not pdf_file:
        return

    save_path = filedialog.asksaveasfilename(
        defaultextension=".doc",
        filetypes=[("Word Document", "*.doc")],
        initialfile=os.path.splitext(os.path.basename(pdf_file))[0] + ".doc"
    )
    if not save_path:
        return

    try:
        cv = Converter(pdf_file)
        cv.convert(save_path, start=0, end=None)
        cv.close()
        messagebox.showinfo("Success", f"✅ PDF converted!\nSaved at:\n{save_path}")
    except Exception as e:
        messagebox.showerror("Error", f"❌ Conversion failed:\n{e}")

def convert_xlsx_to_doc():
    xlsx_file = filedialog.askopenfilename(
        title="Select Excel file",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if not xlsx_file:
        return

    save_path = filedialog.asksaveasfilename(
        defaultextension=".doc",
        filetypes=[("Word Document", "*.doc")],
        initialfile=os.path.splitext(os.path.basename(xlsx_file))[0] + ".doc"
    )
    if not save_path:
        return

    try:
        wb = openpyxl.load_workbook(xlsx_file)
        ws = wb.active

        doc = Document()
        doc.add_heading("Excel Data", level=1)

        for row in ws.iter_rows(values_only=True):
            line = "\t".join([str(cell) if cell is not None else "" for cell in row])
            doc.add_paragraph(line)

        doc.save(save_path)
        messagebox.showinfo("Success", f"✅ Excel converted!\nSaved at:\n{save_path}")
    except Exception as e:
        messagebox.showerror("Error", f"❌ Conversion failed:\n{e}")

# GUI Setup
root = tk.Tk()
root.title("File Converter")
root.geometry("350x200")

label = tk.Label(root, text="Convert Files → Word (.doc)", font=("Arial", 14))
label.pack(pady=15)

btn_pdf = tk.Button(root, text="Convert PDF → DOC", command=convert_pdf_to_doc, bg="#4CAF50", fg="white", padx=10, pady=5)
btn_pdf.pack(pady=5)

btn_xlsx = tk.Button(root, text="Convert XLSX → DOC", command=convert_xlsx_to_doc, bg="#2196F3", fg="white", padx=10, pady=5)
btn_xlsx.pack(pady=5)

root.mainloop()
