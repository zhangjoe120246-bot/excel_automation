from __future__ import annotations

from datetime import timedelta
from decimal import Decimal

from app.config import DEFAULT_COMPANY_PROFILE, DEFAULT_NOTES, DEFAULT_TEMPLATE
from app.exceptions import ValidationError
from app.messages import ERR_DISCOUNT_EXCEEDS
from app.models import QuoteDocument, QuoteField, QuoteItem, QuoteMeta, QuoteTotalRow


def calculate_subtotal(items: list[QuoteItem]) -> Decimal:
    return sum((item.amount for item in items), Decimal("0"))


def format_currency(amount: Decimal) -> str:
    return f"RMB {amount.quantize(Decimal('0.01'))}"


def build_quote_document(
    meta: QuoteMeta,
    items: list[QuoteItem],
    discount: Decimal | None = None,
    template_name: str = DEFAULT_TEMPLATE,
) -> QuoteDocument:
    normalized_discount = discount or Decimal("0")
    subtotal = calculate_subtotal(items)
    total = subtotal - normalized_discount
    if total < 0:
        raise ValidationError(ERR_DISCOUNT_EXCEEDS)

    valid_from = meta.valid_from
    valid_till = meta.valid_till or (valid_from + timedelta(days=14) if valid_from else None)
    quote_number = meta.quote_number or f"QT-{(meta.source_name or meta.customer_name).upper().replace(' ', '-')}"

    head = [
        QuoteField("QUOTATION #", quote_number),
        QuoteField("Valid From", valid_from.isoformat() if valid_from else "-"),
        QuoteField("Valid Till", valid_till.isoformat() if valid_till else "-"),
    ]

    customer_lines = [meta.customer_name]
    if meta.customer_address:
        customer_lines.append(meta.customer_address)
    if meta.customer_contact:
        customer_lines.append(meta.customer_contact)

    totals = [QuoteTotalRow("SUB-TOTAL", subtotal)]
    if normalized_discount > 0:
        totals.append(QuoteTotalRow("DISCOUNT", normalized_discount))
    totals.append(QuoteTotalRow("GRAND TOTAL", total))

    notes = list(DEFAULT_NOTES)
    if meta.remark:
        notes.insert(0, meta.remark)

    return QuoteDocument(
        company=DEFAULT_COMPANY_PROFILE,
        head=head,
        customer=customer_lines,
        items=items,
        totals=totals,
        notes=notes,
        accept=True,
        template_name=template_name,
        source_name=meta.source_name,
    )
