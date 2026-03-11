from __future__ import annotations

from datetime import date
from pathlib import Path
import shutil

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from app.config import (
    INPUT_DATA_START_ROW,
    INPUT_HEADER_ROW,
    INPUT_HEADERS,
    INPUT_LABEL_CELLS,
    METADATA_CELLS,
    OUTPUT_DIR,
    QUOTE_TEMPLATE_PATH,
    RESOURCE_TEMPLATE_PATH,
    REQUIRED_HEADERS,
)
from app.exceptions import ExportError, ValidationError
from app.messages import ERR_INPUT_NOT_FOUND, ERR_MISSING_HEADERS, ERR_WRITE_OUTPUT
from app.models import QuoteDocument
from app.quote_service import build_quote_document
from app.validators import normalize_header, parse_optional_decimal, validate_items, validate_meta


THIN_BORDER = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000"),
)


def ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def create_quote_template(template_path: Path = QUOTE_TEMPLATE_PATH) -> Path:
    ensure_parent(template_path)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Quotation"

    sheet["A1"] = "Quotation"
    sheet["A1"].font = Font(size=18, bold=True)
    sheet.merge_cells("A1:H1")
    sheet["A1"].alignment = Alignment(horizontal="center")

    labels = {
        "A3": "Customer Name",
        "A4": "Contact Person",
        "D3": "Quote Date",
        "A5": "Remark",
    }
    for cell, label in labels.items():
        sheet[cell] = label
        sheet[cell].font = Font(bold=True)

    headers = ["No.", "Product Name", "Specification", "Unit", "Quantity", "Unit Price", "Line Total", "Remark"]
    for column_index, header in enumerate(headers, start=1):
        cell = sheet.cell(row=7, column=column_index)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    widths = {"A": 8, "B": 22, "C": 18, "D": 10, "E": 10, "F": 14, "G": 14, "H": 18}
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width

    for row in range(8, 24):
        for col in range(1, 9):
            sheet.cell(row=row, column=col).border = THIN_BORDER
            sheet.cell(row=row, column=col).alignment = Alignment(vertical="center")

    summary_rows = {
        "F25": "Subtotal",
        "F26": "Discount",
        "F27": "Total",
    }
    for cell, label in summary_rows.items():
        sheet[cell] = label
        sheet[cell].font = Font(bold=True)
        sheet[cell].alignment = Alignment(horizontal="right")
    for cell in ("G25", "G26", "G27"):
        sheet[cell].number_format = '#,##0.00'
        sheet[cell].border = THIN_BORDER

    workbook.save(template_path)
    return template_path


def create_sample_input(sample_path: Path) -> Path:
    ensure_parent(sample_path)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Quote Input"

    for cell, label in INPUT_LABEL_CELLS.items():
        sheet[cell] = label
        sheet[cell].font = Font(bold=True)

    sheet[METADATA_CELLS["customer_name"]] = "Acme Trading"
    sheet[METADATA_CELLS["contact_person"]] = "Liu Wei"
    sheet[METADATA_CELLS["quote_date"]] = date.today().isoformat()
    sheet[METADATA_CELLS["remark"]] = "Sample quotation generated for MVP testing."
    sheet[METADATA_CELLS["discount"]] = "50"

    for column_index, header in enumerate(INPUT_HEADERS, start=1):
        cell = sheet.cell(row=INPUT_HEADER_ROW, column=column_index)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="548235")

    sample_rows = [
        ["Industrial Pump", "IP-200", "pcs", "2", "1250", "Includes installation kit"],
        ["Pressure Valve", "PV-55", "pcs", "6", "180", ""],
        ["Control Panel", "CP-11", "set", "1", "980", "Optional"],
    ]
    for row_offset, values in enumerate(sample_rows, start=INPUT_DATA_START_ROW):
        for column_index, value in enumerate(values, start=1):
            sheet.cell(row=row_offset, column=column_index).value = value

    for col in ("A", "B", "C", "D", "E", "F"):
        sheet.column_dimensions[col].width = 20

    workbook.save(sample_path)
    return sample_path


def bootstrap_assets() -> dict[str, Path]:
    created_paths: dict[str, Path] = {}
    if not QUOTE_TEMPLATE_PATH.exists():
        ensure_parent(QUOTE_TEMPLATE_PATH)
        if RESOURCE_TEMPLATE_PATH.exists():
            shutil.copy2(RESOURCE_TEMPLATE_PATH, QUOTE_TEMPLATE_PATH)
            created_paths["template"] = QUOTE_TEMPLATE_PATH
        else:
            created_paths["template"] = create_quote_template()
    if not OUTPUT_DIR.exists():
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    return created_paths


def create_sample_assets(sample_path: Path) -> Path:
    bootstrap_assets()
    if not sample_path.exists():
        return create_sample_input(sample_path)
    return sample_path


def _extract_headers(sheet) -> dict[str, int]:
    header_map: dict[str, int] = {}
    for column_index in range(1, sheet.max_column + 1):
        value = sheet.cell(row=INPUT_HEADER_ROW, column=column_index).value
        if value is None:
            continue
        header_map[normalize_header(value)] = column_index
    return header_map


def parse_quote_input(workbook_path: Path) -> QuoteDocument:
    if not workbook_path.exists():
        raise ValidationError(ERR_INPUT_NOT_FOUND.format(path=workbook_path))

    workbook = load_workbook(workbook_path, data_only=True)
    sheet = workbook.active

    meta_payload = {key: sheet[cell].value for key, cell in METADATA_CELLS.items()}
    meta = validate_meta(meta_payload)
    discount = parse_optional_decimal(meta_payload.get("discount"), "Discount")

    header_map = _extract_headers(sheet)
    missing_headers = [header for header in REQUIRED_HEADERS if normalize_header(header) not in header_map]
    if missing_headers:
        raise ValidationError(ERR_MISSING_HEADERS.format(headers="，".join(missing_headers)))

    item_payloads: list[dict[str, str]] = []
    for row_index in range(INPUT_DATA_START_ROW, sheet.max_row + 1):
        row_payload = {"_row_number": row_index}
        for header in INPUT_HEADERS:
            column_index = header_map.get(normalize_header(header))
            row_payload[header] = sheet.cell(row=row_index, column=column_index).value if column_index else ""
        item_payloads.append(row_payload)

    items = validate_items(item_payloads)
    return build_quote_document(meta, items, discount)


def _sanitize_filename(value: str) -> str:
    cleaned = "".join(ch for ch in value if ch.isalnum() or ch in (" ", "-", "_")).strip()
    return cleaned.replace(" ", "_") or "customer"


def _build_unique_output_path(output_dir: Path, filename: str) -> Path:
    candidate = output_dir / filename
    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    for index in range(1, 1000):
        deduplicated = output_dir / f"{stem}_{index:02d}{suffix}"
        if not deduplicated.exists():
            return deduplicated
    raise ExportError(ERR_WRITE_OUTPUT.format(path=candidate))


def export_quote_to_excel(document: QuoteDocument, output_dir: Path, template_path: Path = QUOTE_TEMPLATE_PATH) -> Path:
    if not template_path.exists():
        create_quote_template(template_path)
    output_dir.mkdir(parents=True, exist_ok=True)

    workbook = load_workbook(template_path)
    sheet = workbook.active

    sheet["B3"] = document.meta.customer_name
    sheet["B4"] = document.meta.contact_person
    sheet["E3"] = document.meta.quote_date.isoformat() if document.meta.quote_date else ""
    sheet["B5"] = document.meta.remark

    start_row = 8
    for row_offset, item in enumerate(document.items, start=start_row):
        values = [
            row_offset - start_row + 1,
            item.product_name,
            item.specification,
            item.unit,
            float(item.quantity),
            float(item.unit_price),
            float(item.line_total),
            item.remark,
        ]
        for column_index, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_offset, column=column_index)
            cell.value = value
            cell.border = THIN_BORDER
            if column_index in (5, 6, 7):
                cell.number_format = '#,##0.00'

    sheet["G25"] = float(document.subtotal)
    sheet["G26"] = float(document.discount)
    sheet["G27"] = float(document.total)

    filename = f"{_sanitize_filename(document.meta.customer_name)}_quotation.xlsx"
    output_path = _build_unique_output_path(output_dir, filename)
    try:
        workbook.save(output_path)
    except PermissionError as exc:
        raise ExportError(ERR_WRITE_OUTPUT.format(path=output_path)) from exc
    return output_path
