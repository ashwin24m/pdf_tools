import os
import sys
import tempfile
from collections import Counter
from pathlib import Path

import fitz  # PyMuPDF
import pandas as pd
import pdfplumber
import pytesseract
from docx import Document
from pdf2docx import Converter
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pypdf import PdfReader, PdfWriter

# Set Tesseract explicitly only when the deployment provides a custom path.
_tesseract_cmd = os.getenv("TESSERACT_CMD")
if _tesseract_cmd:
    pytesseract.pytesseract.tesseract_cmd = _tesseract_cmd


def _unique_headers(raw_headers):
    """Return non-empty, unique spreadsheet column names."""
    headers = []
    counts = Counter()
    for index, value in enumerate(raw_headers):
        name = str(value).strip() if value is not None else ""
        name = name or f"Column {index + 1}"
        counts[name] += 1
        headers.append(name if counts[name] == 1 else f"{name}_{counts[name]}")
    return headers


def pdf_to_excel(pdf_path, excel_path="output.xlsx"):
    all_tables = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            print(f"Processing page {page_num}/{len(pdf.pages)} for tables...")
            for table in page.extract_tables() or []:
                if not table:
                    continue
                headers = _unique_headers(table[0])
                rows = table[1:] if len(table) > 1 else []
                all_tables.append(pd.DataFrame(rows, columns=headers))

    if all_tables:
        pd.concat(all_tables, ignore_index=True).to_excel(excel_path, index=False)
        print(f"Saved extracted tables to {excel_path}")
        return

    # If no tables are detected, preserve one row per page as a text fallback.
    with pdfplumber.open(pdf_path) as pdf:
        page_text = [page.extract_text() or "" for page in pdf.pages]
    pd.DataFrame({"Page": range(1, len(page_text) + 1), "Text": page_text}).to_excel(
        excel_path, index=False
    )
    print(f"No tables found; saved page text to {excel_path}")


def pdf_to_word(pdf_path, word_path="output.docx"):
    converter = Converter(pdf_path)
    try:
        converter.convert(word_path, start=0, end=None)
    finally:
        converter.close()
    print(f"Saved Word document to {word_path}")


def pdf_to_ppt(pdf_path, ppt_path="output.pptx"):
    presentation = Presentation()
    slide_width = presentation.slide_width
    slide_height = presentation.slide_height
    blank_layout = presentation.slide_layouts[6]

    with fitz.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf, start=1):
            print(f"Rendering page {page_num}/{len(pdf)} as a slide...")
            slide = presentation.slides.add_slide(blank_layout)
            pixmap = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)

            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as image_file:
                image_path = image_file.name
            try:
                pixmap.save(image_path)
                slide.shapes.add_picture(
                    image_path, 0, 0, width=slide_width, height=slide_height
                )
            finally:
                Path(image_path).unlink(missing_ok=True)

    presentation.save(ppt_path)
    print(f"Saved PowerPoint presentation to {ppt_path}")


def compress_pdf(pdf_path, output_path="compressed.pdf"):
    """Apply lossless PDF cleanup/deflation without rasterizing page content."""
    with fitz.open(pdf_path) as document:
        document.save(
            output_path,
            garbage=4,
            deflate=True,
            clean=True,
            deflate_images=True,
            deflate_fonts=True,
        )
    print(f"Optimized PDF saved to {output_path}")


def protect_pdf(pdf_path, output_path="protected.pdf", password=None):
    if not password:
        raise ValueError("A non-empty password is required.")

    reader = PdfReader(pdf_path)
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    writer.encrypt(user_password=password)

    with open(output_path, "wb") as output_file:
        writer.write(output_file)
    print(f"Password-protected PDF saved to {output_path}")


def unprotect_pdf(pdf_path, output_path="unprotected.pdf", password=None):
    if not password:
        raise ValueError("The current password is required.")

    reader = PdfReader(pdf_path)
    if reader.is_encrypted:
        try:
            decrypted = reader.decrypt(password)
        except Exception as exc:
            raise ValueError("Incorrect password or unsupported PDF encryption.") from exc
        if not decrypted:
            raise ValueError("Incorrect password.")

    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)

    with open(output_path, "wb") as output_file:
        writer.write(output_file)
    print(f"Unlocked PDF saved to {output_path}")


def ocr_pdf(pdf_path, output_path="ocr_output.docx", language="eng"):
    document = Document()

    with fitz.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf, start=1):
            print(f"Running OCR on page {page_num}/{len(pdf)}...")
            pixmap = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
            extracted_text = pytesseract.image_to_string(image, lang=language)
            document.add_heading(f"Page {page_num}", level=2)
            document.add_paragraph(extracted_text.strip())

    document.save(output_path)
    print(f"OCR Word document saved to {output_path}")


def detect_mode(pdf_path):
    text_count = 0
    table_count = 0

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            print(f"Analyzing page {page_num}/{len(pdf.pages)}...")
            text = page.extract_text() or ""
            text_count += len(text.split())
            table_count += len(page.find_tables())

    if table_count:
        return "excel"
    if text_count > 200:
        return "word"
    return "ocr"


def main():
    if len(sys.argv) < 2:
        print(
            "Usage: python convert.py <input.pdf> "
            "[--output=auto|excel|word|ppt|compress|protect|unprotect|ocr] "
            "[--password=xxxx]"
        )
        raise SystemExit(1)

    pdf_file = Path(sys.argv[1])
    if not pdf_file.is_file():
        print(f"File not found: {pdf_file}")
        raise SystemExit(1)

    output_mode = "auto"
    password = None
    for argument in sys.argv[2:]:
        if argument.startswith("--output="):
            output_mode = argument.split("=", 1)[1].strip().lower()
        elif argument.startswith("--password="):
            password = argument.split("=", 1)[1]

    if output_mode == "auto":
        output_mode = detect_mode(str(pdf_file))
        print(f"Auto-detected output: {output_mode}")

    output_files = {
        "excel": ("output.xlsx", pdf_to_excel),
        "word": ("output.docx", pdf_to_word),
        "ppt": ("output.pptx", pdf_to_ppt),
        "compress": ("compressed.pdf", compress_pdf),
        "protect": ("protected.pdf", protect_pdf),
        "unprotect": ("unprotected.pdf", unprotect_pdf),
        "ocr": ("ocr_output.docx", ocr_pdf),
    }
    if output_mode not in output_files:
        print("Unknown output mode.")
        raise SystemExit(2)

    output_name, converter = output_files[output_mode]
    if output_mode in {"protect", "unprotect"}:
        converter(str(pdf_file), output_name, password)
    else:
        converter(str(pdf_file), output_name)


if __name__ == "__main__":
    main()
