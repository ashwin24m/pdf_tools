import argparse
import json
import re

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


DEFAULT_DPI = 300
PAGE_MARGIN_INCHES = 0.15
BODY_FONT = "Arial"


def group_words_into_lines(words, tolerance=15):
    """Group page-level OCR words into approximate text lines."""
    sorted_words = sorted(words, key=lambda word: (word["y"], word["x"]))
    lines = []

    for word in sorted_words:
        center_y = word["y"] + word["height"] / 2
        match = next(
            (
                line for line in lines
                if abs(line["center_y"] - center_y) <= tolerance
            ),
            None,
        )

        if match is None:
            lines.append({"center_y": center_y, "words": [word]})
        else:
            match["words"].append(word)

    for line in lines:
        line["words"].sort(key=lambda word: word["x"])

    return sorted(lines, key=lambda line: line["center_y"])


def _set_cell_margins(cell, top=25, start=40, bottom=25, end=40):
    """Set compact cell margins in twentieths of a point (twips)."""
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")

    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)

    for edge, value in (
        ("top", top),
        ("start", start),
        ("bottom", bottom),
        ("end", end),
    ):
        node = tc_mar.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def _set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:fill"), fill)
    shading.set(qn("w:val"), "clear")


def _set_table_geometry(table, page, dpi, table_bbox):
    """Apply scanned-page column widths and horizontal table position."""
    columns = table_bbox["column_boundaries"]
    left_px = columns[0]
    right_px = columns[-1]
    page_margin_px = PAGE_MARGIN_INCHES * dpi
    indent_twips = round(max(0, left_px - page_margin_px) / dpi * 1440)
    width_twips = round((right_px - left_px) / dpi * 1440)

    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    tbl_pr = table._tbl.tblPr

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    tbl_width = tbl_pr.find(qn("w:tblW"))
    if tbl_width is None:
        tbl_width = OxmlElement("w:tblW")
        tbl_pr.append(tbl_width)
    tbl_width.set(qn("w:w"), str(width_twips))
    tbl_width.set(qn("w:type"), "dxa")

    tbl_indent = tbl_pr.find(qn("w:tblInd"))
    if tbl_indent is None:
        tbl_indent = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_indent)
    tbl_indent.set(qn("w:w"), str(indent_twips))
    tbl_indent.set(qn("w:type"), "dxa")

    for column_index in range(len(columns) - 1):
        width = Inches((columns[column_index + 1] - columns[column_index]) / dpi)
        table.columns[column_index].width = width
        for row in table.rows:
            row.cells[column_index].width = width


def _set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    tr_pr.append(repeat)


def _prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _usable_cell_text(cell_data, column_index, is_employee_heading=False):
    """Avoid placing clearly low-confidence OCR debris in the Word table."""
    if is_employee_heading and column_index != 2:
        return ""

    text = (cell_data.get("text") or "").strip()
    confidence = cell_data.get("mean_confidence")

    if not text or confidence is None:
        return ""

    minimum_confidence = 28 if column_index >= 3 else 15
    if confidence < minimum_confidence:
        return ""

    if column_index >= 3:
        # Day-count columns should contain numeric values, not OCR punctuation.
        text = re.sub(r"[^0-9./-]", "", text)

    return text


def _is_employee_heading(row_data):
    """
    Detect a section-label row conservatively.

    In the supplied layout the employee name is confidently recognized in
    column 3, while the other columns contain little or low-confidence text.
    This rule does not depend on any employee's name.
    """
    cells = row_data.get("cells", [])
    candidate = next(
        (cell for cell in cells if cell.get("column_start") == 2),
        None,
    )
    if not candidate or not (candidate.get("text") or "").strip():
        return False

    confidence = candidate.get("mean_confidence") or 0
    if confidence < 75:
        return False

    for cell in cells:
        if cell is candidate:
            continue
        other_confidence = cell.get("mean_confidence") or 0
        if other_confidence >= 45 and (cell.get("text") or "").strip():
            return False

    return True


def _format_cell(cell, text, column_index, font_size=6.0, bold=False):
    """Set editable text and compact formatting in a Word table cell."""
    cell.text = ""
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    _set_cell_margins(cell)

    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.keep_together = True
    paragraph.paragraph_format.line_spacing = Pt(font_size + 0.8)

    if column_index >= 3:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    if text:
        run = paragraph.add_run(text)
        run.font.name = BODY_FONT
        run.font.size = Pt(font_size)
        run.bold = bold


def _format_outside_text(document, words, dpi, first_y=None, final_y=None):
    """Write OCR text outside the main grid as editable Word paragraphs."""
    lines = group_words_into_lines(words)
    if not lines:
        if first_y is not None and final_y is not None:
            gap_px = max(0, final_y - first_y)
            if gap_px:
                spacer = document.add_paragraph()
                spacer.paragraph_format.space_before = Pt(0)
                spacer.paragraph_format.space_after = Pt(gap_px * 72 / dpi)
                spacer.paragraph_format.line_spacing = Pt(1)
                spacer.add_run(" ").font.size = Pt(1)
        return

    previous_center = None
    first_line = True

    for line in lines:
        line_words = line["words"]
        if not line_words:
            continue

        center_y = line["center_y"]
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = Pt(8)

        if first_line and first_y is not None:
            gap_px = max(0, center_y - first_y)
        elif previous_center is not None:
            gap_px = max(0, center_y - previous_center - 12)
        else:
            gap_px = 0

        paragraph.paragraph_format.space_before = Pt(gap_px * 72 / dpi)

        first_x = line_words[0]["x"]
        paragraph.paragraph_format.left_indent = Inches(
            max(0, first_x / dpi - PAGE_MARGIN_INCHES)
        )

        run = paragraph.add_run(" ".join(word["text"] for word in line_words))
        run.font.name = BODY_FONT
        run.font.size = Pt(6.5)

        previous_center = center_y
        first_line = False

    if final_y is not None and previous_center is not None:
        remaining_px = max(0, final_y - previous_center - 12)
        if remaining_px:
            spacer = document.add_paragraph()
            spacer.paragraph_format.space_before = Pt(0)
            spacer.paragraph_format.space_after = Pt(remaining_px * 72 / dpi)
            spacer.paragraph_format.line_spacing = Pt(1)
            spacer.add_run(" ").font.size = Pt(1)


def _add_native_table(document, page, dpi):
    table_data = page["table"]
    rows = table_data["rows"]
    columns = table_data["column_boundaries"]
    row_boundaries = table_data["row_boundaries"]
    row_count = len(row_boundaries) - 1
    column_count = len(columns) - 1

    if row_count <= 0 or column_count <= 0:
        return

    table = document.add_table(rows=row_count, cols=column_count)
    table.style = "Table Grid"
    _set_table_geometry(table, page, dpi, table_data)

    # Determine structural employee-heading rows before populating cells.
    heading_rows = {
        row_data["row"]
        for row_data in rows
        if _is_employee_heading(row_data)
    }

    # Merge vertically continuous cells before inserting text.
    logical_cells = table_data.get("cells", [])
    for cell_data in logical_cells:
        row_start = int(cell_data.get("row_start", 0))
        row_end = int(cell_data.get("row_end", row_start))
        column_start = int(cell_data.get("column_start", 0))

        if (
            row_end > row_start
            and 0 <= row_start < row_count
            and row_end < row_count
            and 0 <= column_start < column_count
        ):
            table.cell(row_start, column_start).merge(
                table.cell(row_end, column_start)
            )

    # Insert content into the top-left cell of each logical cell.
    for cell_data in logical_cells:
        row_start = int(cell_data.get("row_start", 0))
        column_start = int(cell_data.get("column_start", 0))
        if not (0 <= row_start < row_count and 0 <= column_start < column_count):
            continue

        is_heading = row_start in heading_rows
        text = _usable_cell_text(cell_data, column_start, is_heading)

        is_header = row_start == 0
        font_size = 6.2 if is_header else 5.8
        bold = is_header or is_heading

        target = table.cell(row_start, column_start)
        _format_cell(
            target,
            text,
            column_start,
            font_size=font_size,
            bold=bold,
        )

        if is_header:
            _set_cell_shading(target, "E7E7E7")
        elif is_heading and column_start == 2:
            _set_cell_shading(target, "F1F1F1")

    # Match row heights to the PDF grid while allowing additional height if
    # wrapped text needs it.
    for row_index, row in enumerate(table.rows):
        row_height_px = row_boundaries[row_index + 1] - row_boundaries[row_index]
        row.height = Inches(max(0.10, row_height_px / dpi))
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        _prevent_row_split(row)

    if table.rows:
        _set_repeat_table_header(table.rows[0])

    return table


def _add_plain_page(document, page, dpi):
    """Fallback for pages where no table geometry was detected."""
    lines = group_words_into_lines(page.get("words", []))
    previous_center = None

    for line in lines:
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(0)
        if previous_center is not None:
            gap = max(0, line["center_y"] - previous_center - 12)
            paragraph.paragraph_format.space_before = Pt(gap * 72 / dpi)

        paragraph.paragraph_format.left_indent = Inches(
            max(0, line["words"][0]["x"] / dpi - PAGE_MARGIN_INCHES)
        )
        run = paragraph.add_run(
            " ".join(word["text"] for word in line["words"])
        )
        run.font.name = BODY_FONT
        run.font.size = Pt(6.5)
        previous_center = line["center_y"]


def reconstruct_docx(analysis_path, output_path):
    with open(analysis_path, "r", encoding="utf-8") as file:
        pages = json.load(file)

    if not pages:
        raise ValueError("The OCR analysis file contains no pages.")

    document = Document()
    document.styles["Normal"].font.name = BODY_FONT
    document.styles["Normal"].font.size = Pt(6.5)

    for page_index, page in enumerate(pages):
        if page_index:
            document.add_page_break()

        dpi = int(page.get("dpi") or DEFAULT_DPI)
        page_width = page["width"]
        page_height = page["height"]

        section = document.sections[0]
        section.page_width = Inches(page_width / dpi)
        section.page_height = Inches(page_height / dpi)
        section.top_margin = Inches(PAGE_MARGIN_INCHES)
        section.bottom_margin = Inches(PAGE_MARGIN_INCHES)
        section.left_margin = Inches(PAGE_MARGIN_INCHES)
        section.right_margin = Inches(PAGE_MARGIN_INCHES)

        table_data = page.get("table") or {}
        if not table_data.get("detected"):
            _add_plain_page(document, page, dpi)
            continue

        left, top, right, bottom = table_data["bbox"]
        page_words = page.get("words", [])
        top_words = []
        bottom_words = []

        for word in page_words:
            center_x = word["x"] + word["width"] / 2
            center_y = word["y"] + word["height"] / 2

            inside_table = left <= center_x <= right and top <= center_y <= bottom
            if inside_table:
                continue

            if center_y < top:
                top_words.append(word)
            elif center_y > bottom:
                bottom_words.append(word)

        _format_outside_text(
            document,
            top_words,
            dpi,
            first_y=PAGE_MARGIN_INCHES * dpi,
            final_y=top,
        )

        _add_native_table(document, page, dpi)

        _format_outside_text(
            document,
            bottom_words,
            dpi,
            first_y=bottom,
        )

    document.save(output_path)
    print(f"Word document created: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description=(
            "Reconstruct an editable Word document from OCR analysis "
            "using native Word tables and merged cells."
        )
    )
    parser.add_argument(
        "analysis",
        nargs="?",
        default="ocr_analysis.json",
        help="OCR analysis JSON generated by ocr_layout.py",
    )
    parser.add_argument(
        "--output",
        default="ocr_layout_output.docx",
        help="Output DOCX path",
    )
    args = parser.parse_args()

    reconstruct_docx(args.analysis, args.output)
