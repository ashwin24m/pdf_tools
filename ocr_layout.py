
import json

import cv2

import pymupdf

import numpy as np
import pytesseract
from pytesseract import Output


DPI = 300


def render_page(page, dpi=DPI):
    """Render a PDF page as an OpenCV grayscale image."""
    scale = dpi / 72
    pixmap = page.get_pixmap(
        matrix=pymupdf.Matrix(scale, scale),
        colorspace=pymupdf.csGRAY,
        alpha=False,
    )

    image = np.frombuffer(
        pixmap.samples, dtype=np.uint8
    ).reshape(pixmap.height, pixmap.width)

    return image


def detect_table_lines(image):
    """Detect horizontal and vertical lines in a scanned page."""
    _, binary = cv2.threshold(
        image, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )

    height, width = binary.shape

    horizontal_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (max(20, width // 30), 1)
    )
    vertical_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (1, max(20, height // 30))
    )

    horizontal = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, horizontal_kernel
    )
    vertical = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, vertical_kernel
    )

    horizontal_positions = []
    vertical_positions = []

    contours, _ = cv2.findContours(
        horizontal, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE
    )
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if w >= width * 0.05:
            horizontal_positions.append(y + h // 2)

    contours, _ = cv2.findContours(
        vertical, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE
    )
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if h >= height * 0.05:
            vertical_positions.append(x + w // 2)

    return {
        "horizontal": sorted(horizontal_positions),
        "vertical": sorted(vertical_positions),
    }


def extract_words(image):
    """Extract recognized words and their bounding boxes."""
    data = pytesseract.image_to_data(
        image,
        lang="eng",
        output_type=Output.DICT,
        config="--psm 6",
    )

    words = []

    for i, text in enumerate(data["text"]):
        text = text.strip()

        if not text:
            continue

        try:
            confidence = float(data["conf"][i])
        except (ValueError, TypeError):
            continue

        if confidence < 0:
            continue

        words.append({
            "text": text,
            "confidence": confidence,
            "x": data["left"][i],
            "y": data["top"][i],
            "width": data["width"][i],
            "height": data["height"][i],
            "block": data["block_num"][i],
            "paragraph": data["par_num"][i],
            "line": data["line_num"][i],
        })

    return words


def analyze_pdf(pdf_path, dpi=DPI):
    """Analyze each page for OCR words and possible table lines."""
    results = []

    with pymupdf.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf, start=1):
            print(f"Analyzing page {page_number}/{len(pdf)}...")

            image = render_page(page, dpi)
            lines = detect_table_lines(image)
            words = extract_words(image)

            results.append({
                "page": page_number,
                "width": image.shape[1],
                "height": image.shape[0],
                "horizontal_lines": lines["horizontal"],
                "vertical_lines": lines["vertical"],
                "word_count": len(words),
                "words": words,
            })

    return results


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Analyze scanned PDF layout using OCR."
    )
    parser.add_argument("pdf", help="Input PDF path")
    parser.add_argument("--output", default="ocr_analysis.json")
    args = parser.parse_args()

    analysis = analyze_pdf(args.pdf)

    with open(args.output, "w", encoding="utf-8") as file:
        json.dump(analysis, file, indent=2, ensure_ascii=False)

    print(f"Analysis saved to {args.output}")
