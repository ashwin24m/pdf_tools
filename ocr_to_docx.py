
import json
import argparse

import pymupdf
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_LINE_SPACING


def group_words_into_lines(words, tolerance=15):
    """Group OCR words by their vertical positions."""
    sorted_words = sorted(words, key=lambda w: (w["y"], w["x"]))
    lines = []

    for word in sorted_words:
        center_y = word["y"] + word["height"] / 2

        matching_line = None

        for line in lines:
            if abs(line["center_y"] - center_y) <= tolerance:
                matching_line = line
                break

        if matching_line is None:
            lines.append({
                "center_y": center_y,
                "words": [word]
            })
        else:
            matching_line["words"].append(word)

    for line in lines:
        line["words"].sort(key=lambda w: w["x"])

    return sorted(lines, key=lambda line: line["center_y"])


def reconstruct_docx(analysis_path, output_path):
    with open(analysis_path, "r", encoding="utf-8") as file:
        pages = json.load(file)

    document = Document()

    for page_index, page in enumerate(pages):
        if page_index > 0:
            document.add_page_break()

        page_width = page["width"]
        page_height = page["height"]

        section = document.sections[0]

        # Convert rendered pixel dimensions back to PDF points.
        section.page_width = Inches(page_width / 300)
        section.page_height = Inches(page_height / 300)

        section.top_margin = Inches(0.15)
        section.bottom_margin = Inches(0.15)
        section.left_margin = Inches(0.15)
        section.right_margin = Inches(0.15)

        lines = group_words_into_lines(page["words"])

        previous_y = 0

        for line in lines:
            words = line["words"]

            if not words:
                continue

            current_y = line["center_y"]

            paragraph = document.add_paragraph()
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE

            # Approximate vertical spacing.
            vertical_gap = max(0, current_y - previous_y)
            paragraph.paragraph_format.line_spacing = Pt(
                max(6, vertical_gap * 72 / 300)
            )

            # Approximate horizontal positioning.
            first_x = words[0]["x"]
            paragraph.paragraph_format.left_indent = Inches(
                max(0, first_x / 300)
            )

            text = " ".join(word["text"] for word in words)

            run = paragraph.add_run(text)
            run.font.name = "Arial"
            run.font.size = Pt(7)

            previous_y = current_y

    document.save(output_path)
    print(f"Word document created: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Reconstruct an editable Word document from OCR analysis."
    )

    parser.add_argument(
        "analysis",
        nargs="?",
        default="ocr_analysis.json"
    )

    parser.add_argument(
        "--output",
        default="ocr_layout_output.docx"
    )

    args = parser.parse_args()

    reconstruct_docx(args.analysis, args.output)
