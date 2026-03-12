from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Any

from app.exceptions import ValidationError
from app.messages import (
    ERR_AT_LEAST_ONE,
    ERR_CUSTOMER_REQUIRED,
    ERR_DATE_FORMAT,
    ERR_DUPLICATE_ITEMS,
    ERR_EMPTY_VALUE,
    ERR_GT_ZERO,
    ERR_INVALID_NUMBER,
    ERR_NO_ITEMS,
    ERR_NON_NEGATIVE,
    ERR_REQUIRED,
)
from app.models import QuoteItem, QuoteMeta


def normalize_header(value: Any) -> str:
    return " ".join(str(value or "").strip().split()).lower()


def normalize_text(value: Any) -> str:
    return str(value or "").strip()


def parse_decimal(value: Any, field_name: str, row_number: int | None = None) -> Decimal:
    raw_value = normalize_text(value)
    if not raw_value:
        location = f"（第 {row_number} 行）" if row_number else ""
        raise ValidationError(ERR_EMPTY_VALUE.format(field=field_name, location=location))
    normalized_value = raw_value.replace(",", "").replace(" ", "")
    normalized_value = normalized_value.replace("￥", "").replace("¥", "")
    normalized_value = normalized_value.removeprefix("RMB").removeprefix("rmb").removeprefix("CNY").removeprefix("cny")
    if normalized_value.startswith("(") and normalized_value.endswith(")"):
        normalized_value = f"-{normalized_value[1:-1]}"
    try:
        return Decimal(normalized_value)
    except InvalidOperation as exc:
        location = f"（第 {row_number} 行）" if row_number else ""
        raise ValidationError(ERR_INVALID_NUMBER.format(field=field_name, location=location)) from exc


def parse_optional_decimal(value: Any, field_name: str) -> Decimal:
    raw_value = normalize_text(value)
    if not raw_value:
        return Decimal("0")
    return parse_decimal(raw_value, field_name)


def parse_date(value: Any) -> date | None:
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = normalize_text(value)
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValidationError(ERR_DATE_FORMAT)


def validate_meta(meta_payload: dict[str, Any]) -> QuoteMeta:
    customer_name = normalize_text(meta_payload.get("customer_name"))
    if not customer_name:
        raise ValidationError(ERR_CUSTOMER_REQUIRED)
    return QuoteMeta(
        customer_name=customer_name,
        customer_address=normalize_text(meta_payload.get("customer_address")),
        customer_contact=normalize_text(meta_payload.get("customer_contact")),
        quote_number=normalize_text(meta_payload.get("quote_number")),
        valid_from=parse_date(meta_payload.get("valid_from")),
        valid_till=parse_date(meta_payload.get("valid_till")),
        remark=normalize_text(meta_payload.get("remark")),
        source_name=normalize_text(meta_payload.get("source_name")),
    )


def validate_items(item_payloads: list[dict[str, Any]]) -> list[QuoteItem]:
    if not item_payloads:
        raise ValidationError(ERR_AT_LEAST_ONE)

    items: list[QuoteItem] = []
    seen_rows: dict[tuple[str, str, str, str, str], int] = {}
    duplicate_rows: list[tuple[int, int]] = []
    for fallback_row_number, row in enumerate(item_payloads, start=1):
        row_number = int(row.get("_row_number") or fallback_row_number)
        item_name = normalize_text(row.get("Item"))
        description = normalize_text(row.get("Description"))
        raw_unit = normalize_text(row.get("Unit"))
        unit = raw_unit or "pcs"

        if not any(
            [
                item_name,
                description,
                normalize_text(row.get("Quantity")),
                normalize_text(row.get("Unit Price")),
                raw_unit,
            ]
        ):
            continue

        if not item_name:
            raise ValidationError(ERR_REQUIRED.format(field="项目名称", location=f"（第 {row_number} 行）"))
        if not description:
            raise ValidationError(ERR_REQUIRED.format(field="项目描述", location=f"（第 {row_number} 行）"))

        quantity = parse_decimal(row.get("Quantity"), "数量", row_number)
        unit_price = parse_decimal(row.get("Unit Price"), "单价", row_number)
        if quantity <= 0:
            raise ValidationError(ERR_GT_ZERO.format(field="数量", location=f"（第 {row_number} 行）"))
        if unit_price < 0:
            raise ValidationError(ERR_NON_NEGATIVE.format(field="单价", location=f"（第 {row_number} 行）"))

        duplicate_key = (
            item_name.casefold(),
            description.casefold(),
            unit.casefold(),
            str(quantity.normalize()),
            str(unit_price.normalize()),
        )
        existing_row = seen_rows.get(duplicate_key)
        if existing_row is not None:
            duplicate_rows.append((existing_row, row_number))
        else:
            seen_rows[duplicate_key] = row_number

        items.append(
            QuoteItem(
                item_name=item_name,
                description=description,
                unit=unit,
                quantity=quantity,
                unit_price=unit_price,
            )
        )

    if duplicate_rows:
        row_pairs = "，".join(f"{first}/{second}" for first, second in duplicate_rows)
        raise ValidationError(ERR_DUPLICATE_ITEMS.format(rows=row_pairs))

    if not items:
        raise ValidationError(ERR_NO_ITEMS)
    return items
