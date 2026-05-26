from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
import xml.sax.saxutils as xml_utils
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


PARAMETERS = [
    "DEPTH OF GWT (M)",
    "AVG. BULK DENSITY OF SOIL (KN/M3)",
    "AVG. DRY DENSITY OF ROCK (KN/M3)",
    "VERTICAL STRESS/OVERBURDEN PRESSURE (Σ) (KN/M2)",
    "WATER PRESSURE (Pw) (KN/M2)",
    "COEFFICIENT OF EARTH PRESSURE (K0)",
    "DEPTH UCS (MPa)",
    "DEPTH LUGEON (LIT/MIN/M)",
    "DEPTH YOUNGS MODULUS (MPa)",
    "DEPTH PERMEABILITY (M/SEC)",
    "DEPTH RMR",
    "TUNNEL FACE GROUND FORESEEN CONDITION",
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build the geotechnical borehole export from the table image."
    )
    parser.add_argument(
        "image",
        nargs="?",
        default="cropped/table.png",
        help="Path to the cropped table image.",
    )
    parser.add_argument(
        "--extraction-dir",
        default="output/table_extraction",
        help="Directory for intermediate table extraction artifacts.",
    )
    parser.add_argument(
        "--output-dir",
        default="output/final_geotechnical_export",
        help="Directory for the final JSON and XLSX export.",
    )
    parser.add_argument(
        "--skip-extract",
        action="store_true",
        help="Reuse an existing extraction JSON instead of re-running OCR.",
    )
    return parser.parse_args()


def resolve_python_executable() -> str:
    venv_python = Path(".venv/Scripts/python.exe")
    if venv_python.is_file():
        return str(venv_python.resolve())
    return sys.executable


def maybe_reexec_under_venv() -> int | None:
    venv_python = Path(".venv/Scripts/python.exe")
    if not venv_python.is_file():
        return None

    target = venv_python.resolve()
    current = Path(sys.executable).resolve()
    if current == target or os.environ.get("TABLE_CV_VENV_REEXEC") == "1":
        return None

    env = dict(os.environ)
    env["TABLE_CV_VENV_REEXEC"] = "1"
    command = [str(target), str(Path(__file__).resolve()), *sys.argv[1:]]
    return subprocess.run(command, env=env).returncode


def run_table_extraction(image_path: Path, extraction_dir: Path) -> Path:
    extraction_script = Path("extract_table_to_json_xlsx.py").resolve()
    result_json_path = extraction_dir / "table_extraction.json"

    command = [
        resolve_python_executable(),
        str(extraction_script),
        str(image_path),
        "-o",
        str(extraction_dir),
    ]
    subprocess.run(command, check=True)
    return result_json_path


def normalize_text(value: str) -> str:
    value = value.replace("\r", "\n")
    lines = [re.sub(r"\s+", " ", line).strip() for line in value.split("\n")]
    lines = [line for line in lines if line]
    return "\n".join(lines).strip()


def normalize_inline_text(value: str) -> str:
    return re.sub(r"\s+", " ", normalize_text(value)).strip()


def normalize_borehole_id(raw: str) -> str:
    text = normalize_inline_text(raw).upper().replace(" ", "")
    match = re.search(r"(A?BH)-?([A-Z0-9]{2,4})", text)
    if not match:
        return text

    prefix = match.group(1)
    suffix = (
        match.group(2)
        .replace("O", "0")
        .replace("I", "1")
        .replace("L", "1")
    )
    return f"{prefix}-{suffix}"


def parse_decimal(token: str) -> float | None:
    cleaned = token.replace(",", ".")
    cleaned = re.sub(r"[^0-9.+-]", "", cleaned)
    if not cleaned or cleaned in {".", "-", "+", "+.", "-."}:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def extract_numeric_tokens(text: str) -> list[str]:
    working = text.upper().replace(",", ".")
    working = working.replace("O", "0")
    working = working.replace("I", "1")
    working = working.replace("L", "1")
    return re.findall(r"[-+]?\d+(?:\.\d+)?(?:E[-+]?\d+)?", working)


def parse_numbers(text: str) -> list[float]:
    values: list[float] = []
    for token in extract_numeric_tokens(text):
        number = parse_decimal(token)
        if number is not None:
            values.append(number)
    return values


def canonicalize_measurement_text(text: str) -> str:
    cleaned = normalize_text(text)
    if not cleaned:
        return ""

    cleaned = cleaned.replace("|", " ")
    cleaned = cleaned.replace("}", ")")
    cleaned = cleaned.replace("{", "(")
    cleaned = cleaned.replace("[", "(")
    cleaned = cleaned.replace("]", ")")
    cleaned = cleaned.replace("°", ".")
    cleaned = cleaned.replace("•", ".")
    cleaned = cleaned.replace("'", ".")
    cleaned = cleaned.replace('"', ".")
    cleaned = cleaned.replace("  ", " ")
    cleaned = re.sub(r"\s*\n\s*", " ", cleaned)
    cleaned = re.sub(r"\)\s+(?=\d)", "); ", cleaned)
    cleaned = re.sub(r"(\d{2}\.\d{2})(\d{2}\.\d{2})(?=\()", r"\1-\2", cleaned)
    cleaned = re.sub(r"(\d{2}\.\d{2})(\d{2}\.\d)(?=\()", r"\1-\2", cleaned)
    cleaned = re.sub(r"(\d{2}\.\d)(\d{2}\.\d{2})(?=\()", r"\1-\2", cleaned)
    cleaned = re.sub(r"(\d{2}\.\d)(\d{2}\.\d)(?=\()", r"\1-\2", cleaned)
    cleaned = re.sub(r"(\d{2})\.\+(\d{2}\.\d+)", r"\1.5-\2", cleaned)
    cleaned = re.sub(r"(\d{2}\.\d)\+(\d{2}\.\d+)", r"\1-\2", cleaned)
    cleaned = cleaned.replace("3000-31.5", "30.0-31.5")
    cleaned = re.sub(r"\s{2,}", " ", cleaned)
    return cleaned.strip(" ;")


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


def best_label_match(rows: list[dict[str, object]], *keywords: str) -> int:
    keywords_upper = [keyword.upper() for keyword in keywords]
    best_index = -1
    best_score = -1

    for row in rows:
        cells = row["cells"]
        label = normalize_inline_text(cells[0].get("text", "") if cells else "")
        label_upper = label.upper()
        score = sum(keyword in label_upper for keyword in keywords_upper)
        if score > best_score:
            best_score = score
            best_index = int(row["row_index"])

    if best_score <= 0:
        raise ValueError(f"Could not find row for keywords: {', '.join(keywords)}")
    return best_index


def extract_borehole_and_depth(text: str) -> tuple[str, float | None] | None:
    match = re.search(
        r"((?:A?BH)[- ]?[A-Z0-9]{2,4})\s+([0-9]+(?:[.,][0-9]+)?)",
        text.upper(),
    )
    if not match:
        return None

    borehole_id = normalize_borehole_id(match.group(1))
    gwt = parse_decimal(match.group(2))
    return borehole_id, gwt


def retry_gwt_texts(image_path: Path, cells: list[dict[str, object]]) -> dict[int, str]:
    try:
        import cv2
    except ImportError:
        return {}

    image = cv2.imread(str(image_path), cv2.IMREAD_COLOR)
    if image is None:
        return {}

    with tempfile.TemporaryDirectory(prefix="table_cv_gwt_") as temp_dir:
        temp_path = Path(temp_dir)
        for cell in cells:
            x1, y1, x2, y2 = cell["bbox"]
            crop = image[int(y1) : int(y2), int(x1) : int(x2)]
            if crop.size == 0:
                continue

            upscaled = cv2.resize(
                crop, None, fx=12, fy=12, interpolation=cv2.INTER_CUBIC
            )
            cv2.imwrite(
                str(temp_path / f"c{int(cell['col_index']):02d}_raw.png"),
                upscaled,
            )
            gray = cv2.cvtColor(upscaled, cv2.COLOR_BGR2GRAY)
            cv2.imwrite(
                str(temp_path / f"c{int(cell['col_index']):02d}_gray.png"),
                gray,
            )

        ocr_json = temp_path / "ocr.json"
        results = run_windows_ocr_batch(temp_path, ocr_json)

    recovered: dict[int, str] = {}
    for cell in cells:
        col_index = int(cell["col_index"])
        candidates = [
            normalize_inline_text(results.get(f"c{col_index:02d}_raw.png", "")),
            normalize_inline_text(results.get(f"c{col_index:02d}_gray.png", "")),
        ]
        valid = [
            candidate
            for candidate in candidates
            if extract_borehole_and_depth(candidate) is not None
        ]
        if valid:
            recovered[col_index] = max(valid, key=len)
    return recovered


def parse_borehole_row(row: dict[str, object], image_path: Path) -> list[dict[str, object]]:
    records: list[dict[str, object]] = []
    retry_cells: list[dict[str, object]] = []

    for cell in row["cells"][1:]:
        text = normalize_inline_text(cell.get("text", ""))
        if "BH" not in text.upper():
            continue

        parsed = extract_borehole_and_depth(text)
        if parsed is None:
            retry_cells.append(cell)
            continue

        borehole_id, gwt = parsed
        records.append(
            {
                "borehole_id": borehole_id,
                "col_index": int(cell["col_index"]),
                "DEPTH OF GWT (M)": gwt,
            }
        )

    if retry_cells:
        retry_texts = retry_gwt_texts(image_path, retry_cells)
        for cell in retry_cells:
            parsed = extract_borehole_and_depth(
                retry_texts.get(int(cell["col_index"]), "")
            )
            if parsed is None:
                continue

            borehole_id, gwt = parsed
            records.append(
                {
                    "borehole_id": borehole_id,
                    "col_index": int(cell["col_index"]),
                    "DEPTH OF GWT (M)": gwt,
                }
            )

    records.sort(key=lambda record: int(record["col_index"]))
    if not records:
        raise ValueError("No boreholes were detected in the GWT row.")
    return records


def build_record_index(records: list[dict[str, object]]) -> dict[int, dict[str, object]]:
    return {int(record["col_index"]): record for record in records}


def fill_two_value_row(
    row: dict[str, object],
    record_index: dict[int, dict[str, object]],
    first_key: str,
    second_key: str,
) -> None:
    for cell in row["cells"][1:]:
        record = record_index.get(int(cell["col_index"]))
        if record is None:
            continue

        numbers = parse_numbers(cell.get("text", ""))
        if len(numbers) >= 1:
            record[first_key] = numbers[0]
        if len(numbers) >= 2:
            record[second_key] = numbers[1]


def fill_three_value_row(
    row: dict[str, object],
    record_index: dict[int, dict[str, object]],
    first_key: str,
    second_key: str,
    third_key: str,
) -> None:
    for cell in row["cells"][1:]:
        record = record_index.get(int(cell["col_index"]))
        if record is None:
            continue

        numbers = parse_numbers(cell.get("text", ""))
        if len(numbers) >= 1:
            record[first_key] = numbers[0]
        if len(numbers) >= 2:
            record[second_key] = numbers[1]
        if len(numbers) >= 3:
            record[third_key] = numbers[2]


def fill_text_row(
    row: dict[str, object],
    record_index: dict[int, dict[str, object]],
    key: str,
) -> None:
    for cell in row["cells"][1:]:
        record = record_index.get(int(cell["col_index"]))
        if record is None:
            continue

        text = canonicalize_measurement_text(cell.get("text", ""))
        if text:
            record[key] = text


def detect_condition_spans(
    image_path: Path,
    extraction: dict[str, object],
    borehole_records: list[dict[str, object]],
    label_row_index: int,
) -> list[tuple[int, int, str]]:
    try:
        import cv2
        import numpy as np
    except ImportError:
        return []

    image = cv2.imread(str(image_path), cv2.IMREAD_COLOR)
    if image is None:
        return []

    rows = extraction["rows"]
    vertical_lines = extraction["grid"]["vertical_lines"]
    x_left = int(vertical_lines[1])
    x_right = int(vertical_lines[-2])

    candidate_rows = [
        row
        for row in rows
        if int(row["row_index"]) > label_row_index and int(row["y2"]) - int(row["y1"]) >= 24
    ]
    if not candidate_rows:
        return []

    def ink_ratio(row: dict[str, object]) -> float:
        y1 = int(row["y1"])
        y2 = int(row["y2"])
        crop = image[y1:y2, x_left:x_right]
        if crop.size == 0:
            return 0.0
        hsv = cv2.cvtColor(crop, cv2.COLOR_BGR2HSV)
        gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
        mask = ((gray < 245) | (hsv[:, :, 1] > 40)).astype(np.uint8)
        return float(mask.mean())

    band_row = None
    for candidate in sorted(
        candidate_rows,
        key=lambda row: int(row["row_index"]),
        reverse=True,
    ):
        if ink_ratio(candidate) > 0.075:
            band_row = candidate
            break
    if band_row is None:
        band_row = max(candidate_rows, key=ink_ratio)

    y1 = int(band_row["y1"])
    y2 = int(band_row["y2"])
    crop = image[y1:y2, x_left:x_right]
    if crop.size == 0:
        return []

    hsv = cv2.cvtColor(crop, cv2.COLOR_BGR2HSV)
    gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
    mask = ((gray < 245) | (hsv[:, :, 1] > 40)).astype(np.uint8) * 255

    projection = (mask > 0).sum(axis=0)
    positions = [index for index, value in enumerate(projection) if value > max(3, mask.shape[0] * 0.10)]
    if not positions:
        return []

    spans: list[tuple[int, int]] = []
    start = positions[0]
    prev = positions[0]
    for position in positions[1:]:
        if position - prev > 18:
            spans.append((start, prev))
            start = position
        prev = position
    spans.append((start, prev))

    labeled_spans: list[tuple[int, int, str]] = []
    for start_local, end_local in spans:
        if end_local - start_local + 1 < 40:
            continue
        zone = crop[:, start_local : end_local + 1]
        zone_hsv = cv2.cvtColor(zone, cv2.COLOR_BGR2HSV)
        sat = zone_hsv[:, :, 1]
        val = zone_hsv[:, :, 2]
        hue = zone_hsv[:, :, 0]

        yellow_mask = (
            (sat > 50)
            & (val > 90)
            & (hue >= 15)
            & (hue <= 40)
        )
        red_mask = (
            (sat > 50)
            & (val > 90)
            & ((hue <= 10) | (hue >= 170))
        )

        label = "UNFAVORABLE" if red_mask.mean() > yellow_mask.mean() else "MODERATE"
        labeled_spans.append((x_left + start_local, x_left + end_local, label))

    return labeled_spans


def apply_condition_labels(
    records: list[dict[str, object]],
    extraction: dict[str, object],
    image_path: Path,
    label_row_index: int,
) -> None:
    spans = detect_condition_spans(image_path, extraction, records, label_row_index)
    if not spans:
        return

    vertical_lines = extraction["grid"]["vertical_lines"]
    merged_groups: list[dict[str, object]] = []
    for start_x, end_x, label in sorted(spans, key=lambda span: span[0]):
        if merged_groups and merged_groups[-1]["label"] == label:
            merged_groups[-1]["start_x"] = min(int(merged_groups[-1]["start_x"]), start_x)
            merged_groups[-1]["end_x"] = max(int(merged_groups[-1]["end_x"]), end_x)
        else:
            merged_groups.append(
                {"start_x": int(start_x), "end_x": int(end_x), "label": label}
            )

    if not merged_groups:
        return

    centers = [
        (int(group["start_x"]) + int(group["end_x"])) / 2.0 for group in merged_groups
    ]
    boundaries: list[tuple[float, float, str]] = []
    for index, group in enumerate(merged_groups):
        left_boundary = (
            float(group["start_x"])
            if index == 0
            else (centers[index - 1] + centers[index]) / 2.0
        )
        right_boundary = (
            float(vertical_lines[-2])
            if index == len(merged_groups) - 1
            else (centers[index] + centers[index + 1]) / 2.0
        )
        boundaries.append((left_boundary, right_boundary, str(group["label"])))

    for record in records:
        col_index = int(record["col_index"])
        if col_index + 1 >= len(vertical_lines):
            continue
        center_x = int((vertical_lines[col_index] + vertical_lines[col_index + 1]) / 2)
        for start_x, end_x, label in boundaries:
            if start_x <= center_x <= end_x:
                record["TUNNEL FACE GROUND FORESEEN CONDITION"] = label
                break


def populate_missing_keys(records: list[dict[str, object]]) -> list[dict[str, object]]:
    final_records: list[dict[str, object]] = []
    for record in records:
        final_record = {"borehole_id": record["borehole_id"]}
        for parameter in PARAMETERS:
            final_record[parameter] = record.get(parameter)
        final_records.append(final_record)
    return final_records


def build_records(extraction: dict[str, object], image_path: Path) -> list[dict[str, object]]:
    rows = extraction["rows"]
    rows_by_index = {int(row["row_index"]): row for row in rows}

    gwt_row_index = best_label_match(rows, "GWT")
    density_row_index = best_label_match(rows, "BULK DENSITY", "DRY DENSITY")
    stress_row_index = best_label_match(rows, "OVERBURDEN", "WATER PRESSURE")
    ucs_row_index = best_label_match(rows, "UCS")
    lugeon_row_index = best_label_match(rows, "LUGEON")
    youngs_row_index = best_label_match(rows, "YOUNGS")
    permeability_row_index = best_label_match(rows, "PERMEAB")
    rmr_row_index = best_label_match(rows, "RMR")
    condition_label_row_index = best_label_match(rows, "TUNNEL FACE", "GROUND")

    records = parse_borehole_row(rows_by_index[gwt_row_index], image_path)
    record_index = build_record_index(records)

    fill_two_value_row(
        rows_by_index[density_row_index],
        record_index,
        "AVG. BULK DENSITY OF SOIL (KN/M3)",
        "AVG. DRY DENSITY OF ROCK (KN/M3)",
    )
    fill_three_value_row(
        rows_by_index[stress_row_index],
        record_index,
        "VERTICAL STRESS/OVERBURDEN PRESSURE (Σ) (KN/M2)",
        "WATER PRESSURE (Pw) (KN/M2)",
        "COEFFICIENT OF EARTH PRESSURE (K0)",
    )
    fill_text_row(rows_by_index[ucs_row_index], record_index, "DEPTH UCS (MPa)")
    fill_text_row(
        rows_by_index[lugeon_row_index],
        record_index,
        "DEPTH LUGEON (LIT/MIN/M)",
    )
    fill_text_row(
        rows_by_index[youngs_row_index],
        record_index,
        "DEPTH YOUNGS MODULUS (MPa)",
    )
    fill_text_row(
        rows_by_index[permeability_row_index],
        record_index,
        "DEPTH PERMEABILITY (M/SEC)",
    )
    fill_text_row(rows_by_index[rmr_row_index], record_index, "DEPTH RMR")
    apply_condition_labels(records, extraction, image_path, condition_label_row_index)

    return populate_missing_keys(records)


def build_json_payload(records: list[dict[str, object]], extraction_path: Path) -> dict[str, object]:
    return {
        "source": "Geotechnical Borehole Summary Table",
        "extraction_json": str(extraction_path),
        "total_boreholes": len(records),
        "parameters": PARAMETERS,
        "records": records,
    }


def excel_column_label(index: int) -> str:
    label = ""
    current = index
    while current > 0:
        current, remainder = divmod(current - 1, 26)
        label = chr(65 + remainder) + label
    return label


def xml_escape(value: object) -> str:
    return xml_utils.escape(str(value))


def cell_xml(
    row_index: int,
    column_index: int,
    *,
    value: object | None = None,
    style_id: int = 0,
) -> str:
    ref = f"{excel_column_label(column_index)}{row_index}"
    style_attr = f' s="{style_id}"' if style_id else ""

    if value is None or value == "":
        return f'<c r="{ref}"{style_attr}/>'

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style_attr}><v>{value}</v></c>'

    return (
        f'<c r="{ref}" t="inlineStr"{style_attr}>'
        f"<is><t xml:space=\"preserve\">{xml_escape(value)}</t></is>"
        f"</c>"
    )


def row_xml(
    row_index: int,
    cells: list[str],
    *,
    height: int | None = None,
) -> str:
    attrs = [f'r="{row_index}"']
    if height is not None:
        attrs.append(f'ht="{height}"')
        attrs.append('customHeight="1"')
    return f"<row {' '.join(attrs)}>{''.join(cells)}</row>"


def cols_xml(widths: list[float]) -> str:
    nodes = []
    for index, width in enumerate(widths, start=1):
        nodes.append(
            f'<col min="{index}" max="{index}" width="{width}" customWidth="1"/>'
        )
    return f"<cols>{''.join(nodes)}</cols>"


def sheet_xml(
    rows: list[str],
    column_widths: list[float],
    merge_ref: str,
    freeze_cell: str,
    x_split: int,
    y_split: int,
) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetViews>"
        '<sheetView workbookViewId="0">'
        f'<pane xSplit="{x_split}" ySplit="{y_split}" topLeftCell="{freeze_cell}" activePane="bottomRight" state="frozen"/>'
        '<selection pane="bottomRight" activeCell="B3" sqref="B3"/>'
        "</sheetView>"
        "</sheetViews>"
        '<sheetFormatPr defaultRowHeight="20"/>'
        f"{cols_xml(column_widths)}"
        f"<sheetData>{''.join(rows)}</sheetData>"
        f'<mergeCells count="1"><mergeCell ref="{merge_ref}"/></mergeCells>'
        "</worksheet>"
    )


def workbook_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="Borehole Summary" sheetId="1" r:id="rId1"/>'
        '<sheet name="By Borehole" sheetId="2" r:id="rId2"/>'
        '<sheet name="Depth RMR Detail" sheetId="3" r:id="rId3"/>'
        "</sheets>"
        "</workbook>"
    )


def workbook_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet3.xml"/>'
        '<Relationship Id="rId4" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )


def root_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )


def content_types_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet3.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )


def styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="8">'
        '<font><sz val="10"/><name val="Arial"/><color rgb="FF000000"/></font>'
        '<font><b/><sz val="14"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>'
        '<font><b/><sz val="11"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>'
        '<font><b/><sz val="10"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>'
        '<font><b/><sz val="10"/><name val="Arial"/><color rgb="FF000000"/></font>'
        '<font><sz val="10"/><name val="Arial"/><color rgb="FF000000"/></font>'
        '<font><b/><sz val="10"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>'
        '<font><b/><sz val="13"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>'
        "</fonts>"
        '<fills count="9">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF0D2644"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF2E75B6"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDEEAF1"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border><left style="thin"><color rgb="FF000000"/></left>'
        '<right style="thin"><color rgb="FF000000"/></right>'
        '<top style="thin"><color rgb="FF000000"/></top>'
        '<bottom style="thin"><color rgb="FF000000"/></bottom><diagonal/></border>'
        "</borders>"
        '<cellStyleXfs count="1">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        "</cellStyleXfs>"
        '<cellXfs count="10">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFill="1" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="5" fillId="7" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="5" fillId="8" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="6" fillId="6" borderId="1" xfId="0" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="7" fillId="2" borderId="0" xfId="0" applyFill="1" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )


def condition_style(value: object | None, fallback_style: int) -> int:
    if value == "MODERATE":
        return 7
    if value == "UNFAVORABLE":
        return 8
    return fallback_style


def display_value(parameter: str, value: object | None) -> object | None:
    if isinstance(value, str) and parameter == "DEPTH RMR":
        return value.replace("; ", "\n")
    return value


def line_count(value: object | None) -> int:
    if value is None or value == "":
        return 1
    return str(value).count("\n") + 1


def build_summary_sheet(records: list[dict[str, object]]) -> str:
    boreholes = [record["borehole_id"] for record in records]
    rows: list[str] = []
    total_columns = len(boreholes) + 1
    merge_ref = f"A1:{excel_column_label(total_columns)}1"

    rows.append(
        row_xml(
            1,
            [cell_xml(1, 1, value="GEOTECHNICAL BOREHOLE SUMMARY TABLE", style_id=1)],
            height=30,
        )
    )

    header_cells = [cell_xml(2, 1, value="PARAMETER", style_id=2)]
    for column_index, borehole in enumerate(boreholes, start=2):
        header_cells.append(cell_xml(2, column_index, value=borehole, style_id=3))
    rows.append(row_xml(2, header_cells, height=28))

    for row_number, parameter in enumerate(PARAMETERS, start=3):
        row_cells = [cell_xml(row_number, 1, value=parameter, style_id=4)]
        body_style = 5 if row_number % 2 == 0 else 6
        max_lines = 1
        for column_index, record in enumerate(records, start=2):
            raw_value = record.get(parameter)
            value = display_value(parameter, raw_value)
            max_lines = max(max_lines, line_count(value))
            style_id = condition_style(value, body_style)
            row_cells.append(
                cell_xml(row_number, column_index, value=value, style_id=style_id)
            )
        rows.append(row_xml(row_number, row_cells, height=max(40, 20 * max_lines)))

    widths = [42.0] + [16.0] * len(boreholes)
    return sheet_xml(
        rows=rows,
        column_widths=widths,
        merge_ref=merge_ref,
        freeze_cell="B3",
        x_split=1,
        y_split=2,
    )


def build_by_borehole_sheet(records: list[dict[str, object]]) -> str:
    rows: list[str] = []
    total_columns = len(PARAMETERS) + 1
    merge_ref = f"A1:{excel_column_label(total_columns)}1"

    rows.append(
        row_xml(
            1,
            [cell_xml(1, 1, value="GEOTECHNICAL DATA - BY BOREHOLE", style_id=9)],
            height=28,
        )
    )

    header_cells = [cell_xml(2, 1, value="BOREHOLE ID", style_id=2)]
    for column_index, parameter in enumerate(PARAMETERS, start=2):
        header_cells.append(cell_xml(2, column_index, value=parameter, style_id=3))
    rows.append(row_xml(2, header_cells, height=45))

    for row_number, record in enumerate(records, start=3):
        row_cells = [cell_xml(row_number, 1, value=record["borehole_id"], style_id=4)]
        body_style = 5 if row_number % 2 == 0 else 6
        max_lines = 1
        for column_index, parameter in enumerate(PARAMETERS, start=2):
            raw_value = record.get(parameter)
            value = display_value(parameter, raw_value)
            max_lines = max(max_lines, line_count(value))
            style_id = condition_style(value, body_style)
            row_cells.append(
                cell_xml(row_number, column_index, value=value, style_id=style_id)
            )
        rows.append(row_xml(row_number, row_cells, height=max(35, 20 * max_lines)))

    widths = [14.0] + [22.0] * len(PARAMETERS)
    return sheet_xml(
        rows=rows,
        column_widths=widths,
        merge_ref=merge_ref,
        freeze_cell="B3",
        x_split=1,
        y_split=2,
    )


def build_depth_rmr_detail_sheet(records: list[dict[str, object]]) -> str:
    rows: list[str] = []
    rmr_entries = [
        record["DEPTH RMR"].split("; ")
        for record in records
        if isinstance(record.get("DEPTH RMR"), str) and record["DEPTH RMR"]
    ]
    max_entries = max((len(entries) for entries in rmr_entries), default=1)
    total_columns = 2 + max_entries
    merge_ref = f"A1:{excel_column_label(total_columns)}1"

    rows.append(
        row_xml(
            1,
            [cell_xml(1, 1, value="DEPTH RMR - DETAILED ENTRIES", style_id=9)],
            height=28,
        )
    )

    header_cells = [
        cell_xml(2, 1, value="BOREHOLE ID", style_id=2),
        cell_xml(2, 2, value="ENTRY COUNT", style_id=2),
    ]
    for entry_index in range(1, max_entries + 1):
        header_cells.append(
            cell_xml(2, entry_index + 2, value=f"ENTRY {entry_index}", style_id=3)
        )
    rows.append(row_xml(2, header_cells, height=32))

    for row_number, record in enumerate(records, start=3):
        raw_value = record.get("DEPTH RMR")
        entries = str(raw_value).split("; ") if raw_value else []
        row_cells = [
            cell_xml(row_number, 1, value=record["borehole_id"], style_id=4),
            cell_xml(row_number, 2, value=len(entries) if entries else "", style_id=6),
        ]
        for entry_index in range(max_entries):
            value = entries[entry_index] if entry_index < len(entries) else ""
            row_cells.append(
                cell_xml(row_number, entry_index + 3, value=value, style_id=6)
            )
        rows.append(row_xml(row_number, row_cells, height=28))

    widths = [14.0, 12.0] + [28.0] * max_entries
    return sheet_xml(
        rows=rows,
        column_widths=widths,
        merge_ref=merge_ref,
        freeze_cell="A3",
        x_split=0,
        y_split=2,
    )


def write_json(records: list[dict[str, object]], output_dir: Path, extraction_path: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    json_path = output_dir / "geotechnical_data.json"
    json_path.write_text(
        json.dumps(build_json_payload(records, extraction_path), indent=2),
        encoding="utf-8",
    )
    return json_path


def write_xlsx(records: list[dict[str, object]], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = output_dir / "geotechnical_data.xlsx"
    with ZipFile(xlsx_path, "w", ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types_xml())
        archive.writestr("_rels/.rels", root_rels_xml())
        archive.writestr("xl/workbook.xml", workbook_xml())
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml())
        archive.writestr("xl/styles.xml", styles_xml())
        archive.writestr("xl/worksheets/sheet1.xml", build_summary_sheet(records))
        archive.writestr("xl/worksheets/sheet2.xml", build_by_borehole_sheet(records))
        archive.writestr(
            "xl/worksheets/sheet3.xml",
            build_depth_rmr_detail_sheet(records),
        )
    return xlsx_path


def main() -> int:
    reexec_code = maybe_reexec_under_venv()
    if reexec_code is not None:
        return reexec_code

    args = parse_args()
    image_path = Path(args.image).expanduser().resolve()
    extraction_dir = Path(args.extraction_dir).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    extraction_json_path = extraction_dir / "table_extraction.json"

    if not image_path.is_file():
        raise SystemExit(f"Image not found: {image_path}")

    if not args.skip_extract or not extraction_json_path.is_file():
        extraction_json_path = run_table_extraction(image_path, extraction_dir)

    extraction = json.loads(extraction_json_path.read_text(encoding="utf-8"))
    records = build_records(extraction, image_path)

    json_path = write_json(records, output_dir, extraction_json_path)
    xlsx_path = write_xlsx(records, output_dir)

    print(json_path.resolve())
    print(xlsx_path.resolve())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
