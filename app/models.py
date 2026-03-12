from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal


@dataclass(slots=True)
class QuoteItem:
    item_name: str
    description: str
    unit: str
    quantity: Decimal
    unit_price: Decimal

    @property
    def amount(self) -> Decimal:
        return self.quantity * self.unit_price

    @property
    def line_total(self) -> Decimal:
        return self.amount


@dataclass(slots=True)
class QuoteMeta:
    customer_name: str
    customer_address: str = ""
    customer_contact: str = ""
    quote_number: str = ""
    valid_from: date | None = None
    valid_till: date | None = None
    remark: str = ""
    source_name: str = ""


@dataclass(frozen=True, slots=True)
class CompanyProfile:
    name: str
    address: str
    phone: str
    website: str
    email: str
    logo_text: str = ""

    @property
    def lines(self) -> list[str]:
        return [self.name, self.address, self.phone, self.website, self.email]


@dataclass(frozen=True, slots=True)
class QuoteField:
    label: str
    value: str


@dataclass(frozen=True, slots=True)
class QuoteTotalRow:
    label: str
    amount: Decimal


@dataclass(slots=True)
class QuoteDocument:
    company: CompanyProfile
    head: list[QuoteField]
    customer: list[str]
    items: list[QuoteItem]
    totals: list[QuoteTotalRow]
    notes: list[str] = field(default_factory=list)
    accept: bool = True
    template_name: str = "simple"
    source_name: str = ""

    @property
    def customer_name(self) -> str:
        return self.customer[0] if self.customer else "customer"

    @property
    def subtotal(self) -> Decimal:
        for total in self.totals:
            if total.label == "SUB-TOTAL":
                return total.amount
        return Decimal("0")

    @property
    def discount(self) -> Decimal:
        for total in self.totals:
            if total.label == "DISCOUNT":
                return total.amount
        return Decimal("0")

    @property
    def grand_total(self) -> Decimal:
        for total in self.totals:
            if total.label == "GRAND TOTAL":
                return total.amount
        return Decimal("0")
