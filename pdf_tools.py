import os
from typing import List, Tuple
from pdf2docx import Converter
import pdfplumber
import pandas as pd
from PyPDF2 import PdfReader, PdfWriter, PdfMerger


# ==========================================================
# MERGE PDFs
# ==========================================================

def merge_pdfs(pdf_files: List[str], output_file: str) ->str:
    """
    Merge multiple PDFs into one PDF.

    Parameters:
        pdf_files: List of PDF file paths.
        output_file: Output PDF file path.

    Returns:
        Output PDF file path.
    """

    if not pdf_files:
        raise ValueError("No PDF files were provided.")

    merger = PdfMerger()

    try:
        for pdf in pdf_files:
            if not os.path.exists(pdf):
                raise FileNotFoundError(f"File not found:\n{pdf}")

            merger.append(pdf)

        merger.write(output_file)

    finally:
        merger.close()

    return output_file

# ==========================================================
# PDF TO WORD
# ==========================================================

def pdf_to_word(
    pdf_file: str,
    output_file: str
) -> str:
    """
    Convert a PDF to a Microsoft Word (.docx) document.

    Parameters:
        pdf_file: Input PDF.
        output_file: Output DOCX file.

    Returns:
        Output DOCX file path.
    """

    if not os.path.exists(pdf_file):
        raise FileNotFoundError(pdf_file)

    converter = Converter(pdf_file)

    try:
        converter.convert(output_file)
    finally:
        converter.close()

    return output_file
# ==========================================================
# SPLIT PDF AT PAGE
# ==========================================================

def split_pdf(
    pdf_file: str,
    split_page: int,
    output_folder: str
) ->Tuple[str, str]:
    """
    Split a PDF into two PDFs.

    Parameters:
        pdf_file: Input PDF.
        split_page: Page number to split at (1-based).
        output_folder: Folder to save outputs.

    Returns:
        Tuple containing both output file paths.
    """

    if not os.path.exists(pdf_file):
        raise FileNotFoundError(pdf_file)

    os.makedirs(output_folder, exist_ok=True)

    reader = PdfReader(pdf_file)
    total_pages = len(reader.pages)

    if split_page <= 0 or split_page >= total_pages:
        raise ValueError(
            f"Split page must be between 1 and {total_pages - 1}."
        )

    part1 = PdfWriter()
    part2 = PdfWriter()

    for i in range(split_page):
        part1.add_page(reader.pages[i])

    for i in range(split_page, total_pages):
        part2.add_page(reader.pages[i])

    base = os.path.splitext(os.path.basename(pdf_file))[0]

    output1 = os.path.join(output_folder, f"{base}_part1.pdf")
    output2 = os.path.join(output_folder, f"{base}_part2.pdf")

    with open(output1, "wb") as f:
        part1.write(f)

    with open(output2, "wb") as f:
        part2.write(f)

    return output1, output2


# ==========================================================
# SPLIT PDF INTO INDIVIDUAL PAGES
# ==========================================================

def split_pdf_to_pages(
    pdf_file: str,
    output_folder: str
) ->List[str]:
    """
    Split every page into a separate PDF.

    Parameters:
        pdf_file: Input PDF.
        output_folder: Folder to save pages.

    Returns:
        List of generated PDF file paths.
    """

    if not os.path.exists(pdf_file):
        raise FileNotFoundError(pdf_file)

    os.makedirs(output_folder, exist_ok=True)

    reader = PdfReader(pdf_file)

    generated_files = []

    for i, page in enumerate(reader.pages, start=1):
        writer = PdfWriter()
        writer.add_page(page)

        output = os.path.join(output_folder, f"{i}.pdf")

        with open(output, "wb") as f:
            writer.write(f)

        generated_files.append(output)

    return generated_files


# ==========================================================
# PDF TO EXCEL
# ==========================================================

def pdf_to_excel(
    pdf_file: str,
    output_file: str
) ->str:
    """
    Extract tables from a PDF into an Excel workbook.

    Parameters:
        pdf_file: Input PDF.
        output_file: Output Excel file.

    Returns:
        Output Excel file path.
    """

    if not os.path.exists(pdf_file):
        raise FileNotFoundError(pdf_file)

    table_count = 0

    with pdfplumber.open(pdf_file) as pdf:
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

            for page in pdf.pages:
                tables = page.extract_tables()

                for table in tables:

                    if not table:
                        continue

                    table_count += 1

                    df = pd.DataFrame(table)

                    df.to_excel(
                        writer,
                        sheet_name=f"Table_{table_count}",
                        index=False,
                        header=False
                    )

    if table_count == 0:
        raise ValueError("No tables were found in the PDF.")

    return output_file
