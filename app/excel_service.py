from __future__ import annotations

from contextlib import contextmanager
from datetime import date, timedelta
from functools import lru_cache
from pathlib import Path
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
from app.validators import parse_optional_decimal, validate_items, validate_meta


HEADER_SCAN_MAX_ROWS = 30
HEADER_SCAN_MAX_COLS = 16
META_SCAN_MAX_ROWS = 15
META_SCAN_MAX_COLS = 8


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


def _write_dataframe(sheet: Any, start_cell: str, frame: Any, with_header: bool = True) -> None:
    sheet.range(start_cell).options(index=False, header=with_header).value = frame


def _read_fixed_meta(sheet: Any) -> dict[str, Any]:
    return {key: _normalize_scalar(sheet.range(cell).value) for key, cell in METADATA_CELLS.items()}


def _analyze_sheet(sheet: Any) -> dict[str, Any]:
    meta_payload = resolve_metadata_labels(_read_matrix(sheet, META_SCAN_MAX_ROWS, META_SCAN_MAX_COLS), fallback=_read_fixed_meta(sheet))
    header_detection = detect_header_row(_read_matrix(sheet, HEADER_SCAN_MAX_ROWS, HEADER_SCAN_MAX_COLS))
    score = header_detection.score + detect_sheet_name_bonus(getattr(sheet, "name", ""))
    populated_meta = sum(1 for value in meta_payload.values() if _normalize_scalar(value))
    return {
        "sheet": sheet,
        "sheet_name": getattr(sheet, "name", "Sheet1"),
        "meta_payload": meta_payload,
        "header_detection": header_detection,
        "score": score + populated_meta,
    }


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


def _select_input_sheet(workbook: Any) -> dict[str, Any]:
    analyses = [_analyze_sheet(sheet) for sheet in workbook.sheets]
    analyses.sort(key=lambda item: item["score"], reverse=True)
    best_match = analyses[0]
    header_detection = best_match["header_detection"]
    if not header_detection.is_supported:
        _build_missing_headers_error(best_match["sheet_name"], header_detection)
    return best_match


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
    _require_excel_stack()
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
