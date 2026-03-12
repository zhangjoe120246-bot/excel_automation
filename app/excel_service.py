from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, timedelta
from functools import lru_cache
from pathlib import Path
import re
import shutil
from typing import Any, Iterator

try:
    import pandas as pd
except ImportError:  # pragma: no cover
    pd = None

try:
    import xlwings as xw
except ImportError:  # pragma: no cover
    xw = None

try:
    from openpyxl import load_workbook
    from openpyxl import Workbook as OpenpyxlWorkbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except ImportError:  # pragma: no cover
    load_workbook = None
    OpenpyxlWorkbook = None
    Alignment = Border = Font = PatternFill = Side = None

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
)
from app.exceptions import ExportError, ValidationError
from app.input_mapping import (
    build_missing_header_details,
    detect_header_row,
    detect_sheet_name_bonus,
    looks_like_output_template,
    looks_like_product_import_template,
    resolve_header_row,
    resolve_metadata_labels,
)
from app.messages import (
    ERR_EXCEL_RUNTIME,
    ERR_INPUT_NOT_FOUND,
    ERR_OUTPUT_TEMPLATE_LAYOUT,
    ERR_PRODUCT_IMPORT_LAYOUT,
    ERR_SHEET_MISSING_HEADERS,
    ERR_WORKBOOK_LAYOUT,
    ERR_WRITE_OUTPUT,
)
from app.models import QuoteDocument
from app.output_utils import build_output_filename, build_unique_output_path
from app.quote_service import build_quote_document, format_currency
from app.validators import normalize_text, parse_optional_decimal, validate_items, validate_meta


HEADER_SCAN_MAX_ROWS = 30
HEADER_SCAN_MAX_COLS = 16
META_SCAN_MAX_ROWS = 15
META_SCAN_MAX_COLS = 8


@dataclass(frozen=True, slots=True)
class WorkbookAnalysis:
    classification: str
    sheet_name: str
    score: int
    header_row: int | None
    detected_headers: list[str]
    matched_headers: list[str]
    missing_headers: list[str]
    populated_meta_fields: list[str]
    message: str

    @property
    def is_supported(self) -> bool:
        return self.classification == "supported_quote_input"


def ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def _require_excel_stack() -> None:
    missing: list[str] = []
    if pd is None:
        missing.append("pandas")
    if xw is None:
        missing.append("xlwings")
    if missing:
        raise ExportError(f"Excel workflow requires {', '.join(missing)}. Install dependencies first.")


@lru_cache(maxsize=1)
def _probe_excel_runtime_error() -> str | None:
    try:
        _require_excel_stack()
    except ExportError as exc:
        return str(exc)

    try:
        app = xw.App(visible=False, add_book=False)
    except Exception:
        return ERR_EXCEL_RUNTIME

    try:
        return None
    finally:
        try:
            app.quit()
        except Exception:  # pragma: no cover
            pass


def has_excel_runtime() -> bool:
    return _probe_excel_runtime_error() is None


def ensure_excel_runtime() -> None:
    runtime_error = _probe_excel_runtime_error()
    if runtime_error is not None:
        raise ExportError(runtime_error)


@contextmanager
def _excel_app() -> Iterator[Any]:
    ensure_excel_runtime()
    try:
        app = xw.App(visible=False, add_book=False)
    except Exception as exc:
        raise ExportError(ERR_EXCEL_RUNTIME) from exc
    try:
        yield app
    finally:
        try:
            app.quit()
        except Exception:  # pragma: no cover
            pass


def _close_workbook(workbook: Any) -> None:
    try:
        workbook.close()
    except Exception:  # pragma: no cover
        pass


def _save_workbook(workbook: Any, output_path: Path) -> None:
    workbook.save(str(output_path))


def _write_key_value_block(sheet: Any, cells: dict[str, Any]) -> None:
    for cell, value in cells.items():
        sheet.range(cell).value = value


def _normalize_scalar(value: Any) -> Any:
    if pd is not None and pd.isna(value):
        return ""
    return value


def _normalize_matrix(value: Any) -> list[list[Any]]:
    if value is None:
        return []
    if isinstance(value, list):
        if not value:
            return []
        if isinstance(value[0], list):
            return value
        return [value]
    return [[value]]


def _read_matrix(sheet: Any, row_count: int, col_count: int) -> list[list[Any]]:
    return _normalize_matrix(sheet.range((1, 1), (row_count, col_count)).value)


def _cell_ref_to_indexes(cell_ref: str) -> tuple[int, int]:
    letters = "".join(character for character in cell_ref if character.isalpha())
    digits = "".join(character for character in cell_ref if character.isdigit())
    column_index = 0
    for character in letters.upper():
        column_index = column_index * 26 + ord(character) - 64
    return int(digits), column_index


def _read_table_as_dataframe(sheet: Any, header_row: int, start_col: int) -> Any:
    table_values = sheet.range((header_row, start_col)).expand().value
    if not table_values:
        return pd.DataFrame(columns=INPUT_HEADERS)
    if not isinstance(table_values[0], list):
        table_values = [table_values]

    headers = [_normalize_scalar(header) for header in table_values[0]]
    data_rows = table_values[1:]
    frame = pd.DataFrame(data_rows, columns=headers)
    return frame.where(frame.notna(), "")


def _read_sheet_matrix_openpyxl(sheet: Any) -> list[list[Any]]:
    return [list(row) for row in sheet.iter_rows(values_only=True)]


def _read_table_as_dataframe_from_matrix(matrix: list[list[Any]], header_row: int, start_col: int) -> Any:
    if pd is None:
        raise ExportError("Excel parsing requires pandas.")
    if header_row <= 0 or header_row > len(matrix):
        return pd.DataFrame(columns=INPUT_HEADERS)

    relevant_rows = [row[start_col - 1 :] for row in matrix[header_row - 1 :]]
    trimmed_rows: list[list[Any]] = []
    for row in relevant_rows:
        normalized = [_normalize_scalar(value) for value in row]
        if not any(normalize_text(value) for value in normalized):
            if trimmed_rows:
                break
            continue
        trimmed_rows.append(normalized)

    if not trimmed_rows:
        return pd.DataFrame(columns=INPUT_HEADERS)

    headers = trimmed_rows[0]
    data_rows = trimmed_rows[1:]
    frame = pd.DataFrame(data_rows, columns=headers)
    return frame.where(frame.notna(), "")


def _write_dataframe(sheet: Any, start_cell: str, frame: Any, with_header: bool = True) -> None:
    sheet.range(start_cell).options(index=False, header=with_header).value = frame


def _read_fixed_meta(sheet: Any) -> dict[str, Any]:
    return {key: _normalize_scalar(sheet.range(cell).value) for key, cell in METADATA_CELLS.items()}


def _read_fixed_meta_from_matrix(matrix: list[list[Any]]) -> dict[str, Any]:
    payload: dict[str, Any] = {}
    for key, cell_ref in METADATA_CELLS.items():
        row_index, col_index = _cell_ref_to_indexes(cell_ref)
        if 0 < row_index <= len(matrix) and 0 < col_index <= len(matrix[row_index - 1]):
            payload[key] = _normalize_scalar(matrix[row_index - 1][col_index - 1])
        else:
            payload[key] = ""
    return payload


def _analyze_sheet_payload(sheet_name: str, matrix: list[list[Any]], fallback_meta: dict[str, Any]) -> dict[str, Any]:
    meta_payload = resolve_metadata_labels(matrix[:META_SCAN_MAX_ROWS], fallback=fallback_meta)
    header_detection = detect_header_row(matrix[:HEADER_SCAN_MAX_ROWS])
    score = header_detection.score + detect_sheet_name_bonus(sheet_name)
    populated_meta = sum(1 for value in meta_payload.values() if _normalize_scalar(value))
    return {
        "sheet_name": sheet_name,
        "meta_payload": meta_payload,
        "header_detection": header_detection,
        "score": score + populated_meta,
    }


def _analyze_sheet(sheet: Any) -> dict[str, Any]:
    matrix = _read_matrix(sheet, HEADER_SCAN_MAX_ROWS, HEADER_SCAN_MAX_COLS)
    analysis = _analyze_sheet_payload(getattr(sheet, "name", "Sheet1"), matrix, _read_fixed_meta(sheet))
    analysis["sheet"] = sheet
    return analysis


def _analyze_sheet_openpyxl(sheet: Any) -> dict[str, Any]:
    matrix = [
        [sheet.cell(row=row_index, column=column_index).value for column_index in range(1, HEADER_SCAN_MAX_COLS + 1)]
        for row_index in range(1, HEADER_SCAN_MAX_ROWS + 1)
    ]
    return _analyze_sheet_payload(sheet.title, matrix, _read_fixed_meta_from_matrix(matrix))


def _build_missing_headers_error(sheet_name: str, header_detection: Any) -> None:
    missing_headers = build_missing_header_details(header_detection.missing_required_headers)
    detected_headers = "、".join(header_detection.detected_headers) or "无"
    if looks_like_product_import_template(header_detection.header_values):
        raise ValidationError(
            ERR_PRODUCT_IMPORT_LAYOUT.format(
                sheet_name=sheet_name,
                detected_headers=detected_headers,
            )
        )
    if looks_like_output_template(header_detection.header_values):
        raise ValidationError(
            ERR_OUTPUT_TEMPLATE_LAYOUT.format(
                sheet_name=sheet_name,
                detected_headers=detected_headers,
            )
        )
    if header_detection.row_number is None:
        raise ValidationError(
            ERR_WORKBOOK_LAYOUT.format(
                examples=build_missing_header_details(["Item", "Description", "Quantity", "Unit Price"])
            )
        )
    raise ValidationError(
        ERR_SHEET_MISSING_HEADERS.format(
            sheet_name=sheet_name,
            row_number=header_detection.row_number,
            headers=missing_headers,
            detected_headers=detected_headers,
        )
    )


def _build_workbook_analysis(sheet_analysis: dict[str, Any]) -> WorkbookAnalysis:
    header_detection = sheet_analysis["header_detection"]
    detected_headers = [header for header in header_detection.detected_headers if header]
    matched_headers = list(header_detection.matches)
    missing_headers = list(header_detection.missing_required_headers)
    populated_meta_fields = [
        key for key, value in sheet_analysis["meta_payload"].items() if key != "source_name" and _normalize_scalar(value)
    ]
    sheet_name = sheet_analysis["sheet_name"]

    if header_detection.is_supported:
        message = (
            f"工作表“{sheet_name}”可作为报价输入表。"
            f" 已识别表头：{'、'.join(detected_headers) or '无'}。"
        )
        classification = "supported_quote_input"
    elif looks_like_product_import_template(header_detection.header_values):
        message = ERR_PRODUCT_IMPORT_LAYOUT.format(
            sheet_name=sheet_name,
            detected_headers="、".join(detected_headers) or "无",
        )
        classification = "product_import_template"
    elif looks_like_output_template(header_detection.header_values):
        message = ERR_OUTPUT_TEMPLATE_LAYOUT.format(
            sheet_name=sheet_name,
            detected_headers="、".join(detected_headers) or "无",
        )
        classification = "output_template"
    elif header_detection.row_number is None:
        message = ERR_WORKBOOK_LAYOUT.format(
            examples=build_missing_header_details(["Item", "Description", "Quantity", "Unit Price"])
        )
        classification = "unsupported_layout"
    else:
        message = ERR_SHEET_MISSING_HEADERS.format(
            sheet_name=sheet_name,
            row_number=header_detection.row_number,
            headers=build_missing_header_details(missing_headers),
            detected_headers="、".join(detected_headers) or "无",
        )
        classification = "unsupported_layout"

    return WorkbookAnalysis(
        classification=classification,
        sheet_name=sheet_name,
        score=sheet_analysis["score"],
        header_row=header_detection.row_number,
        detected_headers=detected_headers,
        matched_headers=matched_headers,
        missing_headers=missing_headers,
        populated_meta_fields=populated_meta_fields,
        message=message,
    )


def _select_input_sheet(workbook: Any) -> dict[str, Any]:
    analyses = [_analyze_sheet(sheet) for sheet in workbook.sheets]
    analyses.sort(key=lambda item: item["score"], reverse=True)
    best_match = analyses[0]
    header_detection = best_match["header_detection"]
    if not header_detection.is_supported:
        _build_missing_headers_error(best_match["sheet_name"], header_detection)
    return best_match


def analyze_quote_input(workbook_path: Path) -> WorkbookAnalysis:
    if not workbook_path.exists():
        raise ValidationError(ERR_INPUT_NOT_FOUND.format(path=workbook_path))

    analyses: list[dict[str, Any]]
    if has_excel_runtime():
        _require_excel_stack()
        with _excel_app() as app:
            workbook = app.books.open(str(workbook_path), read_only=True)
            try:
                analyses = [_analyze_sheet(sheet) for sheet in workbook.sheets]
            finally:
                _close_workbook(workbook)
    else:
        if load_workbook is None:
            raise ExportError("Input analysis requires a local Excel runtime or the openpyxl package.")
        workbook = load_workbook(workbook_path, read_only=True, data_only=True)
        try:
            analyses = [_analyze_sheet_openpyxl(sheet) for sheet in workbook.worksheets]
        finally:
            workbook.close()

    analyses.sort(key=lambda item: item["score"], reverse=True)
    return _build_workbook_analysis(analyses[0])


def _sample_items_frame() -> Any:
    return pd.DataFrame(
        [
            ["Industrial Pump", "5m stainless steel inline pump", "pcs", "2", "1250"],
            ["Pressure Valve", "High-pressure release valve", "pcs", "6", "180"],
            ["Control Panel", "Wall-mounted control cabinet", "set", "1", "980"],
        ],
        columns=INPUT_HEADERS,
    )


def _sample_meta_payload() -> dict[str, str]:
    return {
        "customer_name": "Acme Trading",
        "customer_address": "188 Harbor Road, Shanghai",
        "customer_contact": "Liu Wei | +86 13800000000 | liu.wei@acme.com",
        "quote_number": "ACME-2026-001",
        "valid_from": date.today().isoformat(),
        "valid_till": (date.today() + timedelta(days=14)).isoformat(),
        "remark": "Installation and onsite support are included.",
        "discount": "50",
    }


def create_quote_template(template_path: Path = QUOTE_TEMPLATE_PATH) -> Path:
    _require_excel_stack()
    ensure_parent(template_path)
    with _excel_app() as app:
        workbook = app.books.add()
        try:
            sheet = workbook.sheets[0]
            sheet.name = "Quotation Layout"
            sheet.range("A1").value = "Quotation layout preview"
            sheet.range("A3").value = "This workbook is a reference template."
            sheet.range("A4").value = "Production files are generated with pandas + xlwings."
            sheet.range("A6").value = "Available templates:"
            sheet.range("A7").value = [["simple"], ["apple"]]
            _save_workbook(workbook, template_path)
        finally:
            _close_workbook(workbook)
    return template_path


def create_sample_input(sample_path: Path) -> Path:
    _require_excel_stack()
    ensure_parent(sample_path)
    with _excel_app() as app:
        workbook = app.books.add()
        try:
            sheet = workbook.sheets[0]
            sheet.name = "Quote Input"

            _write_key_value_block(sheet, INPUT_LABEL_CELLS)
            _write_key_value_block(sheet, {METADATA_CELLS[key]: value for key, value in _sample_meta_payload().items()})

            items_frame = _sample_items_frame()
            _write_dataframe(sheet, f"A{INPUT_HEADER_ROW}", items_frame, with_header=True)
            _save_workbook(workbook, sample_path)
        finally:
            _close_workbook(workbook)
    return sample_path


def create_alias_layout_sample_input(sample_path: Path) -> Path:
    _require_excel_stack()
    ensure_parent(sample_path)
    with _excel_app() as app:
        workbook = app.books.add()
        try:
            sheet = workbook.sheets[0]
            sheet.name = "Customer Quote"

            meta = _sample_meta_payload()
            sheet.range("C2").value = "Customer"
            sheet.range("D2").value = meta["customer_name"]
            sheet.range("C3").value = "Address"
            sheet.range("D3").value = meta["customer_address"]
            sheet.range("C4").value = "Contact Person"
            sheet.range("D4").value = meta["customer_contact"]
            sheet.range("C5").value = "Quote No"
            sheet.range("D5").value = meta["quote_number"]
            sheet.range("C6").value = "Quote Date"
            sheet.range("D6").value = meta["valid_from"]
            sheet.range("C7").value = "Valid Until"
            sheet.range("D7").value = meta["valid_till"]
            sheet.range("C8").value = "Notes"
            sheet.range("D8").value = meta["remark"]
            sheet.range("C9").value = "Discount Amount"
            sheet.range("D9").value = meta["discount"]

            alias_frame = _sample_items_frame().rename(
                columns={
                    "Item": "Product Name",
                    "Description": "Specification",
                    "Unit": "UOM",
                    "Quantity": "Qty",
                    "Unit Price": "Sales Price",
                }
            )
            _write_dataframe(sheet, "B12", alias_frame, with_header=True)
            _save_workbook(workbook, sample_path)
        finally:
            _close_workbook(workbook)
    return sample_path


def create_chinese_layout_sample_input(sample_path: Path) -> Path:
    _require_excel_stack()
    ensure_parent(sample_path)
    with _excel_app() as app:
        workbook = app.books.add()
        try:
            sheet = workbook.sheets[0]
            sheet.name = "报价单"

            meta = _sample_meta_payload()
            sheet.range("A2").value = "客户名称"
            sheet.range("B2").value = meta["customer_name"]
            sheet.range("A3").value = "地址"
            sheet.range("B3").value = meta["customer_address"]
            sheet.range("A4").value = "联系人"
            sheet.range("B4").value = meta["customer_contact"]
            sheet.range("A5").value = "报价单号"
            sheet.range("B5").value = meta["quote_number"]
            sheet.range("A6").value = "报价日期"
            sheet.range("B6").value = meta["valid_from"]
            sheet.range("A7").value = "有效期至"
            sheet.range("B7").value = meta["valid_till"]
            sheet.range("A8").value = "备注"
            sheet.range("B8").value = meta["remark"]
            sheet.range("A9").value = "折扣"
            sheet.range("B9").value = meta["discount"]

            chinese_frame = _sample_items_frame().rename(
                columns={
                    "Item": "品名",
                    "Description": "规格型号",
                    "Unit": "单位",
                    "Quantity": "数量",
                    "Unit Price": "单价",
                }
            )
            _write_dataframe(sheet, "A11", chinese_frame, with_header=True)
            _save_workbook(workbook, sample_path)
        finally:
            _close_workbook(workbook)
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
        create_sample_input(sample_path)
    sample_dir = sample_path.parent
    alias_sample_path = sample_dir / "sample_quote_input_alias_layout.xlsx"
    chinese_sample_path = sample_dir / "sample_quote_input_chinese_layout.xlsx"
    if force or not alias_sample_path.exists():
        create_alias_layout_sample_input(alias_sample_path)
    if force or not chinese_sample_path.exists():
        create_chinese_layout_sample_input(chinese_sample_path)
    return sample_path


def parse_quote_input(workbook_path: Path, template_name: str = DEFAULT_TEMPLATE) -> QuoteDocument:
    if not workbook_path.exists():
        raise ValidationError(ERR_INPUT_NOT_FOUND.format(path=workbook_path))
    if pd is None:
        raise ExportError("Excel parsing requires pandas.")

    if has_excel_runtime():
        _require_excel_stack()
        with _excel_app() as app:
            workbook = app.books.open(str(workbook_path), read_only=True)
            try:
                sheet_analysis = _select_input_sheet(workbook)
                sheet = sheet_analysis["sheet"]
                header_detection = sheet_analysis["header_detection"]
                meta_payload = dict(sheet_analysis["meta_payload"])
                meta_payload["source_name"] = workbook_path.stem
                items_frame = _read_table_as_dataframe(sheet, header_detection.row_number, header_detection.start_col)
            finally:
                _close_workbook(workbook)
    else:
        if load_workbook is None:
            raise ExportError("Excel parsing requires openpyxl when the local Excel runtime is unavailable.")
        workbook = load_workbook(workbook_path, read_only=True, data_only=True)
        try:
            analyses = [_analyze_sheet_openpyxl(sheet) for sheet in workbook.worksheets]
            analyses.sort(key=lambda item: item["score"], reverse=True)
            sheet_analysis = analyses[0]
            header_detection = sheet_analysis["header_detection"]
            if not header_detection.is_supported:
                _build_missing_headers_error(sheet_analysis["sheet_name"], header_detection)
            sheet = next(sheet for sheet in workbook.worksheets if sheet.title == sheet_analysis["sheet_name"])
            matrix = _read_sheet_matrix_openpyxl(sheet)
            meta_payload = dict(sheet_analysis["meta_payload"])
            meta_payload["source_name"] = workbook_path.stem
            items_frame = _read_table_as_dataframe_from_matrix(matrix, header_detection.row_number or INPUT_HEADER_ROW, header_detection.start_col)
        finally:
            workbook.close()

    meta = validate_meta(meta_payload)
    discount = parse_optional_decimal(meta_payload.get("discount"), "折扣")

    header_matches = resolve_header_row(list(items_frame.columns))
    missing_headers = [header for header in header_detection.missing_required_headers if header not in header_matches]
    if missing_headers:
        _build_missing_headers_error(sheet_analysis["sheet_name"], header_detection)

    item_payloads: list[dict[str, Any]] = []
    data_start_row = (header_detection.row_number or INPUT_HEADER_ROW) + 1
    for row_offset, (_, row) in enumerate(items_frame.iterrows(), start=data_start_row):
        row_payload: dict[str, Any] = {"_row_number": row_offset}
        for header in INPUT_HEADERS:
            source_match = header_matches.get(header)
            source_column = source_match.source_name if source_match else ""
            value = row.get(source_column, "") if source_column else ""
            row_payload[header] = _normalize_scalar(value)
        item_payloads.append(row_payload)

    items = validate_items(item_payloads)
    return build_quote_document(meta, items, discount, template_name=template_name)


def export_quote_to_excel(
    document: QuoteDocument,
    output_dir: Path,
    template_path: Path | None = None,
) -> Path:
    if pd is None:
        raise ExportError("Excel export requires pandas.")
    output_dir.mkdir(parents=True, exist_ok=True)
    _ = template_path

    items_frame = pd.DataFrame(
        [
            {
                "Item": item.item_name,
                "Description": item.description,
                "Quantity": f"{item.quantity.normalize()} {item.unit}",
                "Unit Price": format_currency(item.unit_price),
                "Amount": format_currency(item.amount),
            }
            for item in document.items
        ]
    )
    totals_frame = pd.DataFrame([{"Label": total.label, "Amount": format_currency(total.amount)} for total in document.totals])
    head_frame = pd.DataFrame([{"Field": field.label, "Value": field.value} for field in document.head])

    filename = build_output_filename(document.customer_name, document.template_name, "xlsx")
    output_path = build_unique_output_path(output_dir, filename)

    if has_excel_runtime():
        _require_excel_stack()
        with _excel_app() as app:
            workbook = app.books.add()
            try:
                sheet = workbook.sheets[0]
                sheet.name = "Quotation"

                sheet.range("A1").value = document.company.logo_text or document.company.name[:3].upper()
                sheet.range("D1").value = [[line] for line in document.company.lines]
                sheet.range("A6").value = "QUOTATION"
                sheet.range("A8").value = "CUSTOMER"
                sheet.range("A9").value = [[line] for line in document.customer]
                _write_dataframe(sheet, "E8", head_frame, with_header=True)
                _write_dataframe(sheet, "A14", items_frame, with_header=True)

                totals_start = 15 + len(items_frame)
                _write_dataframe(sheet, f"D{totals_start}", totals_frame, with_header=True)

                notes_row = totals_start + len(totals_frame) + 3
                sheet.range(f"A{notes_row}").value = "Notes"
                sheet.range(f"A{notes_row + 1}").value = "\n".join(document.notes)

                if document.accept:
                    accept_row = notes_row + 5
                    sheet.range(f"A{accept_row}").value = "Customer Acceptance"
                    accept_frame = pd.DataFrame([{"Signature": "", "Name": "", "Date": ""}])
                    _write_dataframe(sheet, f"A{accept_row + 1}", accept_frame, with_header=True)

                try:
                    _save_workbook(workbook, output_path)
                except PermissionError as exc:
                    raise ExportError(ERR_WRITE_OUTPUT.format(path=output_path)) from exc
            finally:
                _close_workbook(workbook)
        return output_path

    if OpenpyxlWorkbook is None:
        raise ExportError("Excel export requires openpyxl when the local Excel runtime is unavailable.")

    workbook = OpenpyxlWorkbook()
    sheet = workbook.active
    sheet.title = "Quotation"

    title_font = Font(name="Calibri", size=20, bold=True, color="AD132F")
    section_font = Font(name="Calibri", size=10, bold=True)
    normal_font = Font(name="Calibri", size=10)
    small_font = Font(name="Calibri", size=9, color="666666")
    white_bold_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fill_accent = PatternFill("solid", fgColor="B92D2D" if document.template_name == "apple" else "EFD6DA")
    fill_note = PatternFill("solid", fgColor="FFF7F7" if document.template_name == "apple" else "EFEFEF")
    fill_total = PatternFill("solid", fgColor="FFF7F7" if document.template_name == "apple" else "FAFAFA")
    thin_border = Border(bottom=Side(style="thin", color="D9CBBF"))

    sheet["A1"] = document.company.logo_text or document.company.name[:3].upper()
    sheet["A1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="AD132F")
    for row_index, line in enumerate(document.company.lines, start=1):
        sheet.cell(row=row_index, column=6, value=line).font = small_font

    sheet["A6"] = "QUOTATION"
    sheet["A6"].font = title_font

    for cell_name in ("A8", "B8", "C8", "D8", "E8", "F8", "G8", "H8"):
        sheet[cell_name].fill = fill_accent
    sheet["A8"] = "CUSTOMER"
    sheet["A8"].font = white_bold_font if document.template_name == "apple" else section_font
    if document.template_name != "apple":
        sheet["A8"].fill = fill_accent
    for row_index, line in enumerate(document.customer, start=9):
        sheet.cell(row=row_index, column=1, value=line).font = normal_font
        if document.template_name == "apple":
            sheet.cell(row=row_index, column=1).fill = fill_accent
            sheet.cell(row=row_index, column=1).font = Font(name="Calibri", size=10, color="FFFFFF")
    for offset, field in enumerate(document.head, start=8):
        target = sheet.cell(row=offset, column=6, value=f"{field.label}: {field.value}")
        target.font = Font(name="Calibri", size=10, color="FFFFFF" if document.template_name == "apple" else "000000")
        if document.template_name == "apple":
            target.fill = fill_accent

    header_row = 14
    for column_index, header in enumerate(["Item", "Description", "Quantity", "Unit Price", "Amount"], start=1):
        cell = sheet.cell(row=header_row, column=column_index, value=header)
        cell.font = section_font
        cell.border = Border(top=Side(style="medium", color="000000"), bottom=Side(style="medium", color="000000"))

    for row_offset, item in enumerate(document.items, start=header_row + 1):
        values = [item.item_name, item.description, f"{item.quantity.normalize()} {item.unit}", format_currency(item.unit_price), format_currency(item.amount)]
        for column_index, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_offset, column=column_index, value=value)
            cell.font = normal_font
            cell.border = thin_border

    totals_start = header_row + 1 + len(document.items)
    for offset, total in enumerate(document.totals):
        name_cell = sheet.cell(row=totals_start + offset, column=4, value=total.label)
        value_cell = sheet.cell(row=totals_start + offset, column=5, value=format_currency(total.amount))
        name_cell.font = section_font
        value_cell.font = section_font
        name_cell.fill = fill_total
        value_cell.fill = fill_total

    notes_row = totals_start + len(document.totals) + 2
    sheet.cell(row=notes_row, column=1, value="Notes").font = section_font
    note_cell = sheet.cell(row=notes_row + 1, column=1, value="\n".join(document.notes))
    note_cell.fill = fill_note
    note_cell.font = normal_font
    note_cell.alignment = Alignment(wrap_text=True, vertical="top")

    if document.accept:
        accept_row = notes_row + 4
        sheet.cell(row=accept_row, column=1, value="Customer Acceptance").font = section_font
        for column_index, header in enumerate(["Signature", "Name", "Date"], start=1):
            cell = sheet.cell(row=accept_row + 1, column=column_index, value=header)
            cell.font = small_font
            cell.border = Border(top=Side(style="thin", color="BBBBBB"), left=Side(style="thin", color="BBBBBB"), right=Side(style="thin", color="BBBBBB"), bottom=Side(style="thin", color="BBBBBB"))

    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["B"].width = 28
    sheet.column_dimensions["C"].width = 18
    sheet.column_dimensions["D"].width = 14
    sheet.column_dimensions["E"].width = 14
    sheet.column_dimensions["F"].width = 28
    sheet.freeze_panes = "A14"

    try:
        workbook.save(output_path)
    except PermissionError as exc:
        raise ExportError(ERR_WRITE_OUTPUT.format(path=output_path)) from exc
    return output_path
