from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
import shutil

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from app.config import (
    DEFAULT_TEMPLATE,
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
from app.output_utils import build_unique_output_path, sanitize_filename
from app.quote_service import build_quote_document, format_currency
from app.template_registry import get_template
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
    sheet.title = "Quotation Layout"

    sheet["A1"] = "Quotr-style Excel layout preview"
    sheet["A1"].font = Font(size=18, bold=True)
    sheet["A3"] = "This workbook is a reference template."
    sheet["A4"] = "Actual export files are generated from the Python template system."
    sheet["A6"] = "Available templates:"
    sheet["A7"] = "simple"
    sheet["A8"] = "apple"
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
    sheet[METADATA_CELLS["customer_address"]] = "188 Harbor Road, Shanghai"
    sheet[METADATA_CELLS["customer_contact"]] = "Liu Wei | +86 13800000000 | liu.wei@acme.com"
    sheet[METADATA_CELLS["quote_number"]] = "ACME-2026-001"
    sheet[METADATA_CELLS["valid_from"]] = date.today().isoformat()
    sheet[METADATA_CELLS["valid_till"]] = (date.today() + timedelta(days=14)).isoformat()
    sheet[METADATA_CELLS["remark"]] = "Installation and onsite support are included."
    sheet[METADATA_CELLS["discount"]] = "50"

    for column_index, header in enumerate(INPUT_HEADERS, start=1):
        cell = sheet.cell(row=INPUT_HEADER_ROW, column=column_index)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="548235")

    sample_rows = [
        ["Industrial Pump", "5m stainless steel inline pump", "pcs", "2", "1250"],
        ["Pressure Valve", "High-pressure release valve", "pcs", "6", "180"],
        ["Control Panel", "Wall-mounted control cabinet", "set", "1", "980"],
    ]
    for row_offset, values in enumerate(sample_rows, start=INPUT_DATA_START_ROW):
        for column_index, value in enumerate(values, start=1):
            sheet.cell(row=row_offset, column=column_index).value = value

    for col in ("A", "B", "C", "D", "E"):
        sheet.column_dimensions[col].width = 24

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


def create_sample_assets(sample_path: Path, force: bool = False) -> Path:
    bootstrap_assets()
    if force or not sample_path.exists():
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


def parse_quote_input(workbook_path: Path, template_name: str = DEFAULT_TEMPLATE) -> QuoteDocument:
    if not workbook_path.exists():
        raise ValidationError(ERR_INPUT_NOT_FOUND.format(path=workbook_path))

    workbook = load_workbook(workbook_path, data_only=True)
    sheet = workbook.active

    meta_payload = {key: sheet[cell].value for key, cell in METADATA_CELLS.items()}
    meta_payload["source_name"] = workbook_path.stem
    meta = validate_meta(meta_payload)
    discount = parse_optional_decimal(meta_payload.get("discount"), "折扣")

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
    return build_quote_document(meta, items, discount, template_name=template_name)


def export_quote_to_excel(
    document: QuoteDocument,
    output_dir: Path,
    template_path: Path | None = None,
) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Quotation"
    theme = get_template(document.template_name)

    for column, width in {"A": 16, "B": 20, "C": 22, "D": 14, "E": 16, "F": 18}.items():
        sheet.column_dimensions[column].width = width

    sheet.merge_cells("A1:B4")
    logo_cell = sheet["A1"]
    logo_cell.value = document.company.logo_text or document.company.name[:3].upper()
    logo_cell.fill = PatternFill("solid", fgColor=theme.title_color.replace("#", ""))
    logo_cell.font = Font(size=28, color="FFFFFF", bold=True)
    logo_cell.alignment = Alignment(horizontal="center", vertical="center")

    company_start_row = 1
    for offset, line in enumerate(document.company.lines, start=company_start_row):
        cell = sheet.cell(row=offset, column=4)
        cell.value = line
        cell.alignment = Alignment(horizontal="right")

    sheet["A6"] = "QUOTATION"
    sheet["A6"].font = Font(size=20, bold=True, color=theme.title_color.replace("#", ""))

    sheet["A8"] = "CUSTOMER"
    sheet["A8"].font = Font(bold=True, color=theme.info_text.replace("#", ""))
    sheet["A8"].fill = PatternFill("solid", fgColor=theme.info_background.replace("#", ""))
    sheet.merge_cells("A8:C8")
    for row_offset, line in enumerate(document.customer, start=9):
        sheet.merge_cells(start_row=row_offset, start_column=1, end_row=row_offset, end_column=3)
        sheet.cell(row=row_offset, column=1).value = line
        sheet.cell(row=row_offset, column=1).fill = PatternFill("solid", fgColor=theme.info_background.replace("#", ""))
        sheet.cell(row=row_offset, column=1).font = Font(color=theme.info_text.replace("#", ""))

    info_start_row = 8
    for index, field in enumerate(document.head, start=info_start_row):
        sheet.cell(row=index, column=5).value = field.label
        sheet.cell(row=index, column=5).font = Font(bold=True, color=theme.info_text.replace("#", ""))
        sheet.cell(row=index, column=5).fill = PatternFill("solid", fgColor=theme.info_background.replace("#", ""))
        sheet.cell(row=index, column=6).value = field.value
        sheet.cell(row=index, column=6).font = Font(color=theme.info_text.replace("#", ""))
        sheet.cell(row=index, column=6).fill = PatternFill("solid", fgColor=theme.info_background.replace("#", ""))

    table_start_row = 14
    headers = ["Item", "Quantity", "Unit Price", "Amount"]
    for column_index, header in enumerate(headers, start=1):
        cell = sheet.cell(row=table_start_row, column=column_index)
        cell.value = header
        cell.font = Font(bold=True)
        cell.border = THIN_BORDER

    current_row = table_start_row + 1
    for item in document.items:
        item_cell = sheet.cell(row=current_row, column=1)
        item_cell.value = item.item_name
        sheet.cell(row=current_row + 1, column=1).value = item.description
        sheet.cell(row=current_row + 1, column=1).font = Font(size=10, italic=True, color=theme.muted_text.replace("#", ""))
        sheet.cell(row=current_row, column=2).value = f"{item.quantity.normalize()} {item.unit}"
        sheet.cell(row=current_row, column=3).value = format_currency(item.unit_price)
        sheet.cell(row=current_row, column=4).value = format_currency(item.amount)

        for row_index in (current_row, current_row + 1):
            for column_index in range(1, 5):
                sheet.cell(row=row_index, column=column_index).border = THIN_BORDER
                sheet.cell(row=row_index, column=column_index).alignment = Alignment(vertical="top")
        current_row += 2

    for total in document.totals:
        sheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
        sheet.cell(row=current_row, column=1).value = total.label
        sheet.cell(row=current_row, column=1).alignment = Alignment(horizontal="right")
        sheet.cell(row=current_row, column=1).fill = PatternFill("solid", fgColor=theme.totals_background.replace("#", ""))
        sheet.cell(row=current_row, column=4).value = format_currency(total.amount)
        sheet.cell(row=current_row, column=4).fill = PatternFill("solid", fgColor=theme.totals_background.replace("#", ""))
        for column_index in range(1, 5):
            sheet.cell(row=current_row, column=column_index).border = THIN_BORDER
        current_row += 1

    notes_row = current_row + 2
    sheet["A" + str(notes_row)] = "Notes"
    sheet["A" + str(notes_row)].font = Font(bold=True)
    sheet.merge_cells(start_row=notes_row + 1, start_column=1, end_row=notes_row + 3, end_column=4)
    notes_cell = sheet.cell(row=notes_row + 1, column=1)
    notes_cell.value = "\n".join(document.notes)
    notes_cell.alignment = Alignment(wrap_text=True, vertical="top")
    notes_cell.fill = PatternFill("solid", fgColor=theme.notes_background.replace("#", ""))

    accept_row = notes_row + 6
    if document.accept:
        sheet["A" + str(accept_row)] = "Customer Acceptance"
        for offset, label in enumerate(("Signature", "Name", "Date"), start=0):
            cell = sheet.cell(row=accept_row + 1, column=offset + 1)
            cell.value = label
            cell.border = THIN_BORDER
            sheet.cell(row=accept_row + 2, column=offset + 1).border = THIN_BORDER

    filename = f"{sanitize_filename(document.customer_name)}_{document.template_name}_quotation.xlsx"
    output_path = build_unique_output_path(output_dir, filename)
    try:
        workbook.save(output_path)
    except PermissionError as exc:
        raise ExportError(ERR_WRITE_OUTPUT.format(path=output_path)) from exc
    return output_path
