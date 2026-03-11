from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal


@dataclass(slots=True)
class QuoteItem:
    product_name: str
    specification: str
    unit: str
    quantity: Decimal
    unit_price: Decimal
    remark: str = ""

    @property
    def line_total(self) -> Decimal:
        return self.quantity * self.unit_price


@dataclass(slots=True)
class QuoteMeta:
    customer_name: str
    contact_person: str = ""
    quote_date: date | None = None
    remark: str = ""


@dataclass(slots=True)
class QuoteDocument:
    meta: QuoteMeta
    items: list[QuoteItem]
    subtotal: Decimal
    discount: Decimal
    total: Decimal
