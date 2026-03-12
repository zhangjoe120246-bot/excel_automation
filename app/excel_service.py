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
    REQUIRED_HEADERS,
)
from app.exceptions import ExportError, ValidationError
from app.messages import ERR_EXCEL_RUNTIME, ERR_INPUT_NOT_FOUND, ERR_MISSING_HEADERS, ERR_WRITE_OUTPUT
from app.models import QuoteDocument
from app.output_utils import build_unique_output_path, sanitize_filename
from app.quote_service import build_quote_document, format_currency
from app.validators import normalize_header, parse_optional_decimal, validate_items, validate_meta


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


def _read_table_as_dataframe(sheet: Any) -> Any:
    table_values = sheet.range((INPUT_HEADER_ROW, 1)).expand().value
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
            _write_key_value_block(
                sheet,
                {
                    METADATA_CELLS["customer_name"]: "Acme Trading",
                    METADATA_CELLS["customer_address"]: "188 Harbor Road, Shanghai",
                    METADATA_CELLS["customer_contact"]: "Liu Wei | +86 13800000000 | liu.wei@acme.com",
                    METADATA_CELLS["quote_number"]: "ACME-2026-001",
                    METADATA_CELLS["valid_from"]: date.today().isoformat(),
                    METADATA_CELLS["valid_till"]: (date.today() + timedelta(days=14)).isoformat(),
                    METADATA_CELLS["remark"]: "Installation and onsite support are included.",
                    METADATA_CELLS["discount"]: "50",
                },
            )

            items_frame = pd.DataFrame(
                [
                    ["Industrial Pump", "5m stainless steel inline pump", "pcs", "2", "1250"],
                    ["Pressure Valve", "High-pressure release valve", "pcs", "6", "180"],
                    ["Control Panel", "Wall-mounted control cabinet", "set", "1", "980"],
                ],
                columns=INPUT_HEADERS,
            )
            _write_dataframe(sheet, f"A{INPUT_HEADER_ROW}", items_frame, with_header=True)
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
        return create_sample_input(sample_path)
    return sample_path


def parse_quote_input(workbook_path: Path, template_name: str = DEFAULT_TEMPLATE) -> QuoteDocument:
    if not workbook_path.exists():
        raise ValidationError(ERR_INPUT_NOT_FOUND.format(path=workbook_path))
    _require_excel_stack()

    with _excel_app() as app:
        workbook = app.books.open(str(workbook_path), read_only=True)
        try:
            sheet = workbook.sheets[0]
            meta_payload = {key: _normalize_scalar(sheet.range(cell).value) for key, cell in METADATA_CELLS.items()}
            meta_payload["source_name"] = workbook_path.stem

            items_frame = _read_table_as_dataframe(sheet)
        finally:
            _close_workbook(workbook)

    meta = validate_meta(meta_payload)
    discount = parse_optional_decimal(meta_payload.get("discount"), "折扣")

    header_map = {normalize_header(column): column for column in items_frame.columns}
    missing_headers = [header for header in REQUIRED_HEADERS if normalize_header(header) not in header_map]
    if missing_headers:
        raise ValidationError(ERR_MISSING_HEADERS.format(headers="，".join(missing_headers)))

    item_payloads: list[dict[str, Any]] = []
    for row_offset, (_, row) in enumerate(items_frame.iterrows(), start=INPUT_DATA_START_ROW):
        row_payload: dict[str, Any] = {"_row_number": row_offset}
        for header in INPUT_HEADERS:
            source_column = header_map.get(normalize_header(header))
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

    filename = f"{sanitize_filename(document.customer_name)}_{document.template_name}_quotation.xlsx"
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
