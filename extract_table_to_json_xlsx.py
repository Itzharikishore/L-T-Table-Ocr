from __future__ import annotations

import argparse
import json
import math
import re
import shutil
import subprocess
import xml.sax.saxutils as xml_utils
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import cv2
import numpy as np


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract a ruled table image into JSON and XLSX."
    )
    parser.add_argument(
        "image",
        nargs="?",
        default="cropped/table.png",
        help="Path to the cropped table image.",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default="output/table_extraction",
        help="Directory for JSON, XLSX, and debug artifacts.",
    )
    return parser.parse_args()


def cluster_positions(values: np.ndarray, gap: int = 5) -> list[int]:
    if len(values) == 0:
        return []

    groups: list[list[int]] = [[int(values[0])]]
    for value in values[1:]:
        value = int(value)
        if value - groups[-1][-1] <= gap:
            groups[-1].append(value)
        else:
            groups.append([value])
    return [int(round(sum(group) / len(group))) for group in groups]


def ensure_boundaries(
    positions: list[int],
    image_extent: int,
    prepend_threshold: int,
    append_threshold: int,
) -> list[int]:
    result = list(positions)
    if not result:
        return [0, image_extent - 1]

    if result[0] > prepend_threshold:
        result.insert(0, 0)
    if image_extent - 1 - result[-1] > append_threshold:
        result.append(image_extent - 1)
    return result


def detect_grid(image: np.ndarray) -> tuple[list[int], list[int], dict[str, str]]:
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    _, threshold = cv2.threshold(gray, 215, 255, cv2.THRESH_BINARY_INV)
    height, width = gray.shape

    horizontal_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (max(80, width // 30), 1)
    )
    vertical_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (1, max(35, height // 20))
    )

    horizontal_lines = cv2.morphologyEx(
        threshold, cv2.MORPH_OPEN, horizontal_kernel
    )
    vertical_lines = cv2.morphologyEx(threshold, cv2.MORPH_OPEN, vertical_kernel)

    horizontal_strength = horizontal_lines.sum(axis=1) / 255.0
    vertical_strength = vertical_lines.sum(axis=0) / 255.0

    horizontal_peaks = np.where(horizontal_strength > width * 0.10)[0]
    vertical_peaks = np.where(vertical_strength > height * 0.25)[0]

    y_positions = cluster_positions(horizontal_peaks, gap=5)
    x_positions = cluster_positions(vertical_peaks, gap=5)

    y_positions = ensure_boundaries(
        y_positions, image_extent=height, prepend_threshold=5, append_threshold=8
    )
    x_positions = ensure_boundaries(
        x_positions, image_extent=width, prepend_threshold=15, append_threshold=15
    )

    debug = {
        "horizontal_kernel": f"{horizontal_kernel.shape[1]}x{horizontal_kernel.shape[0]}",
        "vertical_kernel": f"{vertical_kernel.shape[1]}x{vertical_kernel.shape[0]}",
    }
    return x_positions, y_positions, debug


def make_debug_overlay(
    image: np.ndarray, x_positions: list[int], y_positions: list[int]
) -> np.ndarray:
    overlay = image.copy()
    for x in x_positions:
        cv2.line(overlay, (x, 0), (x, image.shape[0] - 1), (0, 165, 255), 2)
    for y in y_positions:
        cv2.line(overlay, (0, y), (image.shape[1] - 1, y), (0, 200, 0), 2)
    return overlay


def dark_ratio(image: np.ndarray) -> float:
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    dark = np.count_nonzero(gray < 230)
    return dark / max(1, gray.size)


def strip_grid_lines(binary_inv: np.ndarray) -> np.ndarray:
    height, width = binary_inv.shape
    horizontal = cv2.morphologyEx(
        binary_inv,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(cv2.MORPH_RECT, (max(12, width // 2), 1)),
    )
    vertical = cv2.morphologyEx(
        binary_inv,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(12, height // 2))),
    )
    without_lines = cv2.subtract(binary_inv, horizontal)
    without_lines = cv2.subtract(without_lines, vertical)
    return without_lines


def add_ocr_border(image: np.ndarray, border: int, *, value: int = 255) -> np.ndarray:
    if border <= 0:
        return image
    if image.ndim == 2:
        fill_value: int | tuple[int, int, int] = value
    else:
        fill_value = (value, value, value)
    return cv2.copyMakeBorder(
        image,
        border,
        border,
        border,
        border,
        cv2.BORDER_CONSTANT,
        value=fill_value,
    )


def preprocess_for_ocr(
    cell: np.ndarray,
    *,
    rotation: str = "none",
    profile: str = "clean",
) -> np.ndarray:
    working = cell.copy()

    if rotation == "ccw":
        working = cv2.rotate(working, cv2.ROTATE_90_COUNTERCLOCKWISE)
    elif rotation == "cw":
        working = cv2.rotate(working, cv2.ROTATE_90_CLOCKWISE)

    border = max(3, int(round(min(working.shape[:2]) * 0.08)))
    working = add_ocr_border(working, border)

    scale = 4
    if rotation != "none":
        scale = 6
    if min(working.shape[:2]) < 45:
        scale += 2

    working = cv2.resize(
        working, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC
    )
    gray = cv2.cvtColor(working, cv2.COLOR_BGR2GRAY)
    sharpened = cv2.filter2D(
        gray, -1, np.array([[0, -1, 0], [-1, 5, -1], [0, -1, 0]])
    )

    if profile == "plain":
        _, binary = cv2.threshold(
            sharpened, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU
        )
        return binary

    blurred = cv2.GaussianBlur(sharpened, (3, 3), 0)
    _, binary_inv = cv2.threshold(
        blurred, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )
    binary_inv = strip_grid_lines(binary_inv)

    # Reconnect thin character fragments after line removal.
    binary_inv = cv2.dilate(
        binary_inv, cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2)), iterations=1
    )

    return 255 - binary_inv


def save_preprocessed_variants(
    cell_image: np.ndarray,
    stem: str,
    prep_dir: Path,
    save_rotated: bool,
) -> list[Path]:
    created: list[Path] = []

    normal_path = prep_dir / f"{stem}__normal.png"
    cv2.imwrite(
        str(normal_path),
        preprocess_for_ocr(cell_image, rotation="none", profile="clean"),
    )
    created.append(normal_path)

    normal_plain_path = prep_dir / f"{stem}__normal_plain.png"
    cv2.imwrite(
        str(normal_plain_path),
        preprocess_for_ocr(cell_image, rotation="none", profile="plain"),
    )
    created.append(normal_plain_path)

    if save_rotated:
        for rotation in ("ccw", "cw"):
            clean_path = prep_dir / f"{stem}__rot_{rotation}.png"
            cv2.imwrite(
                str(clean_path),
                preprocess_for_ocr(
                    cell_image, rotation=rotation, profile="clean"
                ),
            )
            created.append(clean_path)

            plain_path = prep_dir / f"{stem}__rot_{rotation}_plain.png"
            cv2.imwrite(
                str(plain_path),
                preprocess_for_ocr(
                    cell_image, rotation=rotation, profile="plain"
                ),
            )
            created.append(plain_path)

    return created


def normalize_text(text: str) -> str:
    text = text.replace("\r", "\n")
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.split("\n")]
    lines = [line for line in lines if line]
    return "\n".join(lines).strip()


def ocr_score(text: str) -> tuple[int, int, int, int]:
    inline = normalize_text(text).replace("\n", " ")
    if not inline:
        return (-10_000, 0, 0, 0)

    digits = len(re.findall(r"\d", inline))
    alpha = len(re.findall(r"[A-Za-z]", inline))
    spans = len(
        re.findall(r"\d+(?:[.,]\d+)?\s*-\s*\d+(?:[.,]\d+)?", inline)
    )
    parenthetical = len(re.findall(r"\([^)]*\)", inline))
    scientific = len(re.findall(r"10[^0-9A-Za-z]{0,3}[0-9]{1,2}", inline))
    borehole = len(re.findall(r"\bA?BH[- ]?\d", inline.upper()))
    suspicious = len(re.findall(r"[€£¢§]", inline))
    score = (
        spans * 40
        + parenthetical * 18
        + scientific * 12
        + borehole * 25
        + digits * 3
        + alpha
        - suspicious * 8
    )
    return score, digits, alpha, len(inline)


def choose_best_text(candidates: list[str]) -> str:
    cleaned = [normalize_text(candidate) for candidate in candidates if candidate]
    if not cleaned:
        return ""
    return max(cleaned, key=ocr_score)


def run_windows_ocr_batch(prep_dir: Path, output_json: Path) -> dict[str, str]:
    command = [
        "powershell",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(Path("windows_ocr_batch.ps1").resolve()),
        "-InputDir",
        str(prep_dir.resolve()),
        "-OutputJson",
        str(output_json.resolve()),
    ]
    subprocess.run(command, check=True)
    return json.loads(output_json.read_text(encoding="utf-8-sig"))


def index_to_column_label(index: int) -> str:
    label = ""
    current = index
    while current > 0:
        current, remainder = divmod(current - 1, 26)
        label = chr(65 + remainder) + label
    return label


def make_xlsx(matrix: list[list[str]], output_path: Path) -> None:
    def cell_xml(ref: str, value: str) -> str:
        escaped = xml_utils.escape(value)
        return (
            f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
            f"{escaped}</t></is></c>"
        )

    rows_xml: list[str] = []
    for row_index, row in enumerate(matrix, start=1):
        cell_nodes: list[str] = []
        for column_index, value in enumerate(row, start=1):
            if value == "":
                continue
            ref = f"{index_to_column_label(column_index)}{row_index}"
            cell_nodes.append(cell_xml(ref, value))
        rows_xml.append(f'<row r="{row_index}">{"".join(cell_nodes)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>"
        f'{"".join(rows_xml)}'
        "</sheetData>"
        "</worksheet>"
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="ExtractedTable" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_path, "w", ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", root_rels)
        archive.writestr("xl/workbook.xml", workbook_xml)
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        archive.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def main() -> int:
    args = parse_args()
    image_path = Path(args.image).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    prep_dir = output_dir / "preprocessed_cells"
    ocr_json_path = output_dir / "ocr_results.json"
    result_json_path = output_dir / "table_extraction.json"
    result_xlsx_path = output_dir / "table_extraction.xlsx"
    debug_overlay_path = output_dir / "grid_overlay.png"

    if not image_path.is_file():
        raise SystemExit(f"Image not found: {image_path}")

    if prep_dir.exists():
        shutil.rmtree(prep_dir)
    prep_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    image = cv2.imread(str(image_path), cv2.IMREAD_COLOR)
    if image is None:
        raise SystemExit(f"Could not read image: {image_path}")

    x_positions, y_positions, debug_params = detect_grid(image)
    cv2.imwrite(str(debug_overlay_path), make_debug_overlay(image, x_positions, y_positions))

    rows_output: list[dict[str, object]] = []
    matrix: list[list[str]] = []
    prep_variants: dict[str, list[str]] = {}

    for row_index in range(len(y_positions) - 1):
        y1 = y_positions[row_index]
        y2 = y_positions[row_index + 1]
        row_cells: list[dict[str, object]] = []
        matrix_row: list[str] = []

        for col_index in range(len(x_positions) - 1):
            x1 = x_positions[col_index]
            x2 = x_positions[col_index + 1]
            cell = image[y1:y2, x1:x2]
            if cell.size == 0:
                text = ""
                row_cells.append(
                    {
                        "row_index": row_index,
                        "col_index": col_index,
                        "bbox": [int(x1), int(y1), int(x2), int(y2)],
                        "text": text,
                    }
                )
                matrix_row.append(text)
                continue

            content = dark_ratio(cell) > 0.006
            text = ""
            stem = f"r{row_index:02d}_c{col_index:02d}"
            if content:
                variants = save_preprocessed_variants(
                    cell_image=cell,
                    stem=stem,
                    prep_dir=prep_dir,
                    save_rotated=(col_index > 0),
                )
                prep_variants[stem] = [variant.name for variant in variants]

            row_cells.append(
                    {
                        "row_index": row_index,
                        "col_index": col_index,
                        "bbox": [int(x1), int(y1), int(x2), int(y2)],
                        "has_content": bool(content),
                        "text": text,
                    }
                )
            matrix_row.append(text)

        rows_output.append(
            {
                "row_index": row_index,
                "y1": int(y1),
                "y2": int(y2),
                "cells": row_cells,
            }
        )
        matrix.append(matrix_row)

    raw_ocr = run_windows_ocr_batch(prep_dir=prep_dir, output_json=ocr_json_path)

    for row in rows_output:
        for cell in row["cells"]:
            stem = f"r{cell['row_index']:02d}_c{cell['col_index']:02d}"
            variant_names = prep_variants.get(stem, [])
            candidates = [raw_ocr.get(name, "") for name in variant_names]
            best_text = choose_best_text(candidates)
            cell["ocr_candidates"] = {
                name: normalize_text(raw_ocr.get(name, "")) for name in variant_names
            }
            cell["text"] = best_text
            matrix[cell["row_index"]][cell["col_index"]] = best_text

    result = {
        "source_image": str(image_path),
        "image_size": {"width": int(image.shape[1]), "height": int(image.shape[0])},
        "grid": {
            "vertical_lines": [int(value) for value in x_positions],
            "horizontal_lines": [int(value) for value in y_positions],
            "debug": debug_params,
        },
        "rows": rows_output,
        "matrix": matrix,
    }

    result_json_path.write_text(json.dumps(result, indent=2), encoding="utf-8")
    make_xlsx(matrix=matrix, output_path=result_xlsx_path)

    print(result_json_path)
    print(result_xlsx_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
