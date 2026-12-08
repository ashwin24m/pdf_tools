import argparse
import json

import cv2
import numpy as np
import pymupdf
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
    return np.frombuffer(
        pixmap.samples, dtype=np.uint8
    ).reshape(pixmap.height, pixmap.width)


def _group_positions(positions, tolerance=5):
    """Collapse adjacent detected pixels into one line coordinate."""
    if not positions:
        return []

    groups = [[positions[0]]]
    for position in positions[1:]:
        if position - groups[-1][-1] <= tolerance:
            groups[-1].append(position)
        else:
            groups.append([position])

    return [int(round(sum(group) / len(group))) for group in groups]


def _projection_lines(mask, axis, minimum_ratio=0.45, tolerance=5):
    """Find long rule lines using a projection of a morphology mask."""
    projection = np.count_nonzero(mask, axis=axis)
    maximum = int(projection.max()) if projection.size else 0
    if maximum == 0:
        return []

    threshold = max(10, int(maximum * minimum_ratio))
    positions = np.flatnonzero(projection >= threshold).tolist()
    return _group_positions(positions, tolerance=tolerance)


def detect_table_lines(image):
    """Detect long horizontal and vertical rules on a scanned page."""
    _, binary = cv2.threshold(
        image, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )
    height, width = binary.shape

    horizontal_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (max(30, width // 35), 1)
    )
    vertical_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (1, max(30, height // 35))
    )

    horizontal = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, horizontal_kernel
    )
    vertical = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, vertical_kernel
    )

    # Close small breaks caused by text touching or interrupting scanned rules.
    horizontal = cv2.morphologyEx(
        horizontal, cv2.MORPH_CLOSE,
        cv2.getStructuringElement(cv2.MORPH_RECT, (max(5, width // 250), 1))
    )
    vertical = cv2.morphologyEx(
        vertical, cv2.MORPH_CLOSE,
        cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(5, height // 250)))
    )

    horizontal_positions = _projection_lines(
        horizontal, axis=1, minimum_ratio=0.40
    )
    vertical_positions = _projection_lines(
        vertical, axis=0, minimum_ratio=0.35
    )

    return {
        "horizontal": horizontal_positions,
        "vertical": vertical_positions,
    }


def select_dense_horizontal_cluster(horizontal_positions):
    """
    Exclude isolated horizontal rules outside the table.

    Table borders are usually separated by relatively small row intervals.
    A large gap compared with the typical interval is treated as a break
    between unrelated page content and the table grid.
    """
    positions = sorted(set(horizontal_positions))
    if len(positions) < 3:
        return positions

    gaps = np.diff(positions)
    typical_gap = float(np.median(gaps))
    gap_limit = max(100, typical_gap * 2.5)

    clusters = []
    current = [positions[0]]

    for previous, current_position in zip(positions, positions[1:]):
        if current_position - previous <= gap_limit:
            current.append(current_position)
        else:
            clusters.append(current)
            current = [current_position]

    clusters.append(current)

    # Prefer the cluster with the most rule lines; use its vertical span
    # as a tie-breaker. This avoids including isolated rules in page text.
    return max(
        clusters,
        key=lambda cluster: (len(cluster), cluster[-1] - cluster[0])
    )


def detect_table_geometry(image, lines=None):
    """
    Detect a dominant ruled table and describe its grid.

    Coordinates are pixel coordinates in the rendered page. The detector
    deliberately reports geometry rather than guessing table text or meaning.
    """
    height, width = image.shape[:2]
    lines = lines or detect_table_lines(image)
    horizontal = select_dense_horizontal_cluster(lines["horizontal"])
    vertical = lines["vertical"]

    if len(horizontal) < 3 or len(vertical) < 3:
        return {
            "detected": False,
            "reason": "Not enough long horizontal or vertical rules",
            "bbox": None,
            "column_boundaries": [],
            "row_boundaries": [],
            "rows": [],
        }

    # The table is the region covered by the outermost reliable grid rules.
    left, right = min(vertical), max(vertical)
    top, bottom = min(horizontal), max(horizontal)

    if right - left < width * 0.25 or bottom - top < height * 0.08:
        return {
            "detected": False,
            "reason": "Detected rules do not form a sufficiently large table",
            "bbox": None,
            "column_boundaries": [],
            "row_boundaries": [],
            "rows": [],
        }

    # Keep only rules inside the candidate table and include its outer edges.
    columns = sorted(set(
        [left, right] +
        [x for x in vertical if left <= x <= right]
    ))
    rows = sorted(set(
        [top, bottom] +
        [y for y in horizontal if top <= y <= bottom]
    ))

    # Remove implausibly close duplicate boundaries caused by scan noise.
    columns = _group_positions(columns, tolerance=8)
    rows = _group_positions(rows, tolerance=6)

    row_records = []
    for row_index in range(len(rows) - 1):
        y1, y2 = rows[row_index], rows[row_index + 1]
        if y2 - y1 < 5:
            continue

        cells = []
        for column_index in range(len(columns) - 1):
            x1, x2 = columns[column_index], columns[column_index + 1]
            if x2 - x1 < 5:
                continue
            cells.append({
                "column": column_index,
                "bbox": [x1, y1, x2, y2],
            })

        row_records.append({
            "row": len(row_records),
            "bbox": [left, y1, right, y2],
            "cells": cells,
        })

    return {
        "detected": True,
        "bbox": [left, top, right, bottom],
        "column_boundaries": columns,
        "row_boundaries": rows,
        "column_count": max(0, len(columns) - 1),
        "row_count": len(row_records),
        "rows": row_records,
    }


def extract_words(image, psm=6):
    """Extract recognized words and their bounding boxes."""
    data = pytesseract.image_to_data(
        image,
        lang="eng",
        output_type=Output.DICT,
        config=f"--psm {psm}",
    )

    words = []
    for i, raw_text in enumerate(data["text"]):
        text = raw_text.strip()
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
            "x": int(data["left"][i]),
            "y": int(data["top"][i]),
            "width": int(data["width"][i]),
            "height": int(data["height"][i]),
            "block": int(data["block_num"][i]),
            "paragraph": int(data["par_num"][i]),
            "line": int(data["line_num"][i]),
        })

    return words


def _has_vertical_separator(image, x, y1, y2, line_width=5):
    """
    Check whether a vertical rule separates two adjacent cells in one row.

    The check uses the original grayscale pixels rather than the long-line
    morphology mask, because merged-cell separators may be shorter than the
    full-page line-detection kernel.
    """
    height, width = image.shape[:2]
    x1 = max(0, x - line_width)
    x2 = min(width, x + line_width + 1)
    y1 = min(height, max(0, y1 + 5))
    y2 = min(height, max(y1, y2 - 5))

    if x2 <= x1 or y2 <= y1:
        return False

    strip = image[y1:y2, x1:x2]
    if strip.size == 0:
        return False

    _, binary = cv2.threshold(
        strip, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )
    row_coverage = np.count_nonzero(binary, axis=1) >= max(1, int((x2 - x1) * 0.25))
    return float(np.mean(row_coverage)) >= 0.35


def _ocr_cell(image, bbox, psm=6, padding=5):
    """Run OCR on a cropped cell and return text plus confidence."""
    x1, y1, x2, y2 = bbox
    height, width = image.shape[:2]

    x1 = max(0, min(width, x1 + padding))
    x2 = max(x1, min(width, x2 - padding))
    y1 = max(0, min(height, y1 + padding))
    y2 = max(y1, min(height, y2 - padding))

    crop = image[y1:y2, x1:x2]
    if crop.size == 0:
        return {"text": "", "word_count": 0, "mean_confidence": None}

    # Upscale small cell crops to help Tesseract read compact text.
    if crop.shape[0] < 100 or crop.shape[1] < 500:
        crop = cv2.resize(
            crop, None, fx=1.5, fy=1.5, interpolation=cv2.INTER_CUBIC
        )

    data = pytesseract.image_to_data(
        crop,
        lang="eng",
        output_type=Output.DICT,
        config=f"--psm {psm}",
    )

    recognized = []
    confidences = []
    for raw_text, raw_confidence in zip(data["text"], data["conf"]):
        text = raw_text.strip()
        if not text:
            continue
        try:
            confidence = float(raw_confidence)
        except (TypeError, ValueError):
            continue
        if confidence < 0:
            continue
        recognized.append(text)
        confidences.append(confidence)

    return {
        "text": " ".join(recognized),
        "word_count": len(recognized),
        "mean_confidence": (
            round(sum(confidences) / len(confidences), 2)
            if confidences else None
        ),
    }


def _has_horizontal_separator(
    image, y, x1, x2, search_radius=12,
    darkness_threshold=220, minimum_coverage=0.45
):
    """
    Detect a horizontal rule inside one column at a candidate row boundary.

    The page-wide detector can find a row boundary from the other columns even
    when this column has no rule. Searching a small vertical band handles the
    slight skew/offset in scanned rules. Coverage is measured across the cell
    width, so isolated text is less likely to look like a separator.
    """
    height, width = image.shape[:2]
    left = max(0, min(width, x1 + 8))
    right = max(left, min(width, x2 - 8))
    top = max(0, y - search_radius)
    bottom = min(height, y + search_radius + 1)

    if right <= left or bottom <= top:
        return False

    region = image[top:bottom, left:right]
    row_coverage = np.mean(region < darkness_threshold, axis=1)
    return bool(row_coverage.size and float(row_coverage.max()) >= minimum_coverage)


def _ocr_cell(image, bbox, psm=6, padding=5, numeric=False, center_only=False):
    """Run OCR on a cell crop, with a numeric mode for day-count columns."""
    x1, y1, x2, y2 = bbox
    height, width = image.shape[:2]

    x1 = max(0, min(width, x1 + padding))
    x2 = max(x1, min(width, x2 - padding))
    y1 = max(0, min(height, y1 + padding))
    y2 = max(y1, min(height, y2 - padding))

    if center_only:
        # Vertically merged total cells contain one centered value. Avoid
        # signatures/page-footers or other content near the cell edges.
        cell_height = y2 - y1
        y1 += int(cell_height * 0.25)
        y2 -= int(cell_height * 0.25)

    crop = image[y1:y2, x1:x2]
    if crop.size == 0:
        return {"text": "", "word_count": 0, "mean_confidence": None}

    if numeric:
        # Merged total cells need their original grayscale appearance; the
        # centered value can be faint and thresholding may erase its strokes.
        # Single-row numeric cells benefit from adaptive thresholding.
        scale = 2 if center_only or crop.shape[0] > 120 else 3
        crop = cv2.resize(
            crop, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC
        )
        if not center_only:
            crop = cv2.adaptiveThreshold(
                crop, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                cv2.THRESH_BINARY, 31, 7
            )
        config = (
            f"--psm {psm} "
            "-c tessedit_char_whitelist=0123456789./-"
        )
    else:
        if crop.shape[0] < 100 or crop.shape[1] < 500:
            crop = cv2.resize(
                crop, None, fx=1.5, fy=1.5,
                interpolation=cv2.INTER_CUBIC
            )
        config = f"--psm {psm}"

    data = pytesseract.image_to_data(
        crop,
        lang="eng",
        output_type=Output.DICT,
        config=config,
    )

    recognized = []
    confidences = []
    for raw_text, raw_confidence in zip(data["text"], data["conf"]):
        text = raw_text.strip()
        if not text:
            continue
        try:
            confidence = float(raw_confidence)
        except (TypeError, ValueError):
            continue
        if confidence < 0:
            continue
        recognized.append(text)
        confidences.append(confidence)

    return {
        "text": " ".join(recognized),
        "word_count": len(recognized),
        "mean_confidence": (
            round(sum(confidences) / len(confidences), 2)
            if confidences else None
        ),
    }


def assign_words_to_cells(words, table, image=None, cell_psm=6):
    """
    Assign OCR to logical cells, including cells vertically merged over rows.

    A page-wide horizontal rule may still exist because it crosses the other
    columns. Therefore, each column is checked independently to determine
    whether a boundary is present in that column or the cell continues down.
    """
    if not table.get("detected"):
        return []

    rows = table["row_boundaries"]
    columns = table["column_boundaries"]
    row_count = len(rows) - 1
    column_count = len(columns) - 1

    # Detect row spans independently for each column.
    spans_by_column = []
    for column_index in range(column_count):
        x1, x2 = columns[column_index], columns[column_index + 1]
        spans = []
        row_start = 0

        for boundary_index in range(1, row_count):
            boundary_y = rows[boundary_index]
            has_separator = (
                image is None or
                _has_horizontal_separator(image, boundary_y, x1, x2)
            )
            if has_separator:
                spans.append((row_start, boundary_index - 1))
                row_start = boundary_index

        spans.append((row_start, row_count - 1))
        spans_by_column.append(spans)

    cells_by_row = [[] for _ in range(row_count)]
    all_cells = []

    for column_index, spans in enumerate(spans_by_column):
        x1, x2 = columns[column_index], columns[column_index + 1]

        for row_start, row_end in spans:
            y1, y2 = rows[row_start], rows[row_end + 1]
            bbox = [x1, y1, x2, y2]
            row_span = row_end - row_start + 1
            # Row 0 is the table header, whose last three columns are text.
            numeric = column_index >= 3 and row_start > 0

            if image is not None:
                cell_ocr = _ocr_cell(
                    image,
                    bbox,
                    psm=cell_psm,
                    numeric=numeric,
                    center_only=(numeric and row_span > 1),
                )
            else:
                cell_words = []
                for word in words:
                    center_x = word["x"] + word["width"] / 2
                    center_y = word["y"] + word["height"] / 2
                    if x1 <= center_x < x2 and y1 <= center_y < y2:
                        cell_words.append(word)

                cell_words.sort(key=lambda item: (item["y"], item["x"]))
                cell_ocr = {
                    "text": " ".join(item["text"] for item in cell_words),
                    "word_count": len(cell_words),
                    "mean_confidence": (
                        round(
                            sum(item["confidence"] for item in cell_words) /
                            len(cell_words), 2
                        ) if cell_words else None
                    ),
                }

            cell = {
                "row_start": row_start,
                "row_end": row_end,
                "row_span": row_span,
                "column_start": column_index,
                "column_end": column_index,
                "column_span": 1,
                "merged": row_span > 1,
                "bbox": bbox,
                **cell_ocr,
            }
            cells_by_row[row_start].append(cell)
            all_cells.append(cell)

    assigned_rows = []
    for row_index in range(row_count):
        assigned_rows.append({
            "row": row_index,
            "bbox": [columns[0], rows[row_index], columns[-1], rows[row_index + 1]],
            "cells": sorted(
                cells_by_row[row_index],
                key=lambda cell: cell["column_start"]
            ),
        })

    table["cells"] = all_cells
    table["merged_cell_count"] = sum(1 for cell in all_cells if cell["merged"])
    return assigned_rows

def analyze_pdf(pdf_path, dpi=DPI, psm=6):
    """Analyze each page for OCR words and ruled-table geometry."""
    results = []

    with pymupdf.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf, start=1):
            print(f"Analyzing page {page_number}/{len(pdf)}...")

            image = render_page(page, dpi)
            lines = detect_table_lines(image)
            table = detect_table_geometry(image, lines)
            words = extract_words(image, psm=psm)

            if table.get("detected"):
                table["rows"] = assign_words_to_cells(
                    words, table, image=image
                )

            results.append({
                "page": page_number,
                "width": image.shape[1],
                "height": image.shape[0],
                "dpi": dpi,
                "horizontal_lines": lines["horizontal"],
                "vertical_lines": lines["vertical"],
                "table": table,
                "word_count": len(words),
                "words": words,
            })

    return results


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Analyze scanned PDF layout using OCR and table geometry."
    )
    parser.add_argument("pdf", help="Input PDF path")
    parser.add_argument("--output", default="ocr_analysis.json")
    parser.add_argument("--dpi", type=int, default=DPI)
    parser.add_argument(
        "--psm", type=int, default=6,
        help="Tesseract page segmentation mode (default: 6)"
    )
    args = parser.parse_args()

    analysis = analyze_pdf(args.pdf, dpi=args.dpi, psm=args.psm)

    with open(args.output, "w", encoding="utf-8") as file:
        json.dump(analysis, file, indent=2, ensure_ascii=False)

    print(f"Analysis saved to {args.output}")
    for page in analysis:
        table = page["table"]
        if table["detected"]:
            print(
                f"Page {page['page']}: table detected "
                f"({table['row_count']} row bands, "
                f"{table['column_count']} columns, "
                f"{table.get('merged_cell_count', 0)} vertically merged cells)"
            )
        else:
            print(f"Page {page['page']}: no table detected ({table['reason']})")
