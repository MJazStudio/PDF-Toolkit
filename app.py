import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

from pdf_tools import (
    merge_pdfs,
    split_pdf,
    split_pdf_to_pages,
    pdf_to_excel,
    pdf_to_word,
)

# ==========================================================
# Merge PDFs
# ==========================================================

def merge_tool():

    files = filedialog.askopenfilenames(
        title="Select PDFs to Merge",
        filetypes=[("PDF Files", "*.pdf")]
    )

    if len(files) < 2:
        return

    output = filedialog.asksaveasfilename(
        title="Save Merged PDF",
        defaultextension=".pdf",
        filetypes=[("PDF Files", "*.pdf")]
    )

    if not output:
        return

    try:
        merge_pdfs(list(files), output)
        messagebox.showinfo("Success", "PDFs merged successfully!")

    except Exception as e:
        messagebox.showerror("Error", str(e))


# ==========================================================
# Split PDF
# ==========================================================

def split_tool():

    pdf = filedialog.askopenfilename(
        title="Select PDF",
        filetypes=[("PDF Files", "*.pdf")]
    )

    if not pdf:
        return

    folder = filedialog.askdirectory(
        title="Select Output Folder"
    )

    if not folder:
        return

    split_all = messagebox.askyesno(
        "Split PDF",
        "Do you want to split every page into separate PDFs?\n\n"
        "Yes = Every page\n"
        "No = Split into two PDFs"
    )

    try:

        if split_all:

            split_pdf_to_pages(pdf, folder)

        else:

            page = simpledialog.askinteger(
                "Split PDF",
                "Enter the page number to split at:",
                minvalue=1
            )

            if page is None:
                return

            split_pdf(pdf, page, folder)

        messagebox.showinfo(
            "Success",
            "PDF split successfully!"
        )

    except Exception as e:
        messagebox.showerror("Error", str(e))


# ==========================================================
# PDF to Excel
# ==========================================================

def excel_tool():

    pdf = filedialog.askopenfilename(
        title="Select PDF",
        filetypes=[("PDF Files", "*.pdf")]
    )

    if not pdf:
        return

    output = filedialog.asksaveasfilename(
        title="Save Excel File",
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")]
    )

    if not output:
        return

    try:

        pdf_to_excel(pdf, output)

        messagebox.showinfo(
            "Success",
            "Excel file created successfully!"
        )

    except Exception as e:
        messagebox.showerror("Error", str(e))

# ==========================================================
# PDF to Word
# ==========================================================

def word_tool():

    pdf = filedialog.askopenfilename(
        title="Select PDF",
        filetypes=[("PDF Files", "*.pdf")]
    )

    if not pdf:
        return

    output = filedialog.asksaveasfilename(
        title="Save Word File",
        defaultextension=".docx",
        filetypes=[("Word Documents", "*.docx")]
    )

    if not output:
        return

    try:

        pdf_to_word(pdf, output)

        messagebox.showinfo(
            "Success",
            "Word document created successfully!"
        )

    except Exception as e:
        messagebox.showerror("Error", str(e))
# ==========================================================
# GUI
# ==========================================================

root = tk.Tk()
root.title("PDF Toolkit")
root.geometry("350x350")
root.resizable(False, False)

title = tk.Label(
    root,
    text="PDF Toolkit",
    font=("Arial", 18, "bold")
)
title.pack(pady=20)

# ==========================================================
# Tool Buttons
# ==========================================================

tools = [
    ("Merge PDFs", merge_tool),
    ("Split PDF", split_tool),
    ("PDF → Excel", excel_tool),
    ("PDF → Word", word_tool),
]

for text, command in tools:
    tk.Button(
        root,
        text=text,
        width=25,
        height=2,
        command=command,
        font=("Arial", 11)
    ).pack(pady=5)

root.mainloop()
