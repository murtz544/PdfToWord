import tkinter as tk
from tkinter import filedialog, messagebox
from pdf2docx import Converter
import os

def convert_pdf_to_docx():
    # Ask for PDF file
    pdf_file = filedialog.askopenfilename(
        title="Select PDF file",
        filetypes=[("PDF files", "*.pdf")]
    )
    if not pdf_file:
        return

    # Ask where to save DOCX
    save_path = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document", "*.docx")],
        initialfile=os.path.splitext(os.path.basename(pdf_file))[0] + ".docx"
    )
    if not save_path:
        return

    try:
        cv = Converter(pdf_file)
        cv.convert(save_path, start=0, end=None)
        cv.close()
        messagebox.showinfo("Success", f"✅ Converted!\nSaved at:\n{save_path}")
    except Exception as e:
        messagebox.showerror("Error", f"❌ Conversion failed:\n{e}")

# GUI Setup
root = tk.Tk()
root.title("PDF to Word Converter")
root.geometry("300x150")

label = tk.Label(root, text="Convert PDF → Word", font=("Arial", 14))
label.pack(pady=20)

btn = tk.Button(root, text="Select PDF & Convert", command=convert_pdf_to_docx, bg="#4CAF50", fg="white", padx=10, pady=5)
btn.pack()

root.mainloop()
