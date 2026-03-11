from __future__ import annotations

from decimal import Decimal

from app.exceptions import ValidationError
from app.messages import ERR_DISCOUNT_EXCEEDS
from app.models import QuoteDocument, QuoteItem, QuoteMeta


def calculate_subtotal(items: list[QuoteItem]) -> Decimal:
    return sum((item.line_total for item in items), Decimal("0"))


def build_quote_document(meta: QuoteMeta, items: list[QuoteItem], discount: Decimal | None = None) -> QuoteDocument:
    normalized_discount = discount or Decimal("0")
    subtotal = calculate_subtotal(items)
    total = subtotal - normalized_discount
    if total < 0:
        raise ValidationError(ERR_DISCOUNT_EXCEEDS)
    return QuoteDocument(
        meta=meta,
        items=items,
        subtotal=subtotal,
        discount=normalized_discount,
        total=total,
    )
