from datetime import date
from decimal import Decimal
import unittest

from app.exceptions import ValidationError
from app.models import QuoteItem, QuoteMeta
from app.quote_service import build_quote_document, calculate_subtotal


class QuoteServiceTests(unittest.TestCase):
    def test_calculate_subtotal(self) -> None:
        items = [
            QuoteItem("Pump", "Industrial pump", "pcs", Decimal("2"), Decimal("100")),
            QuoteItem("Valve", "Pressure valve", "pcs", Decimal("1"), Decimal("50")),
        ]
        self.assertEqual(calculate_subtotal(items), Decimal("250"))

    def test_build_quote_document_creates_quotr_style_sections(self) -> None:
        items = [QuoteItem("Pump", "Industrial pump", "pcs", Decimal("2"), Decimal("100"))]
        meta = QuoteMeta(
            customer_name="Acme",
            customer_address="Shanghai",
            customer_contact="Liu Wei",
            quote_number="ACME-001",
            valid_from=date(2026, 3, 12),
            valid_till=date(2026, 3, 26),
            remark="Handle with care",
            source_name="sample_quote_input",
        )

        document = build_quote_document(meta, items, Decimal("20"), template_name="apple")

        self.assertEqual(document.company.name, "Excel Automation Studio")
        self.assertEqual(document.customer[0], "Acme")
        self.assertEqual(document.head[0].label, "QUOTATION #")
        self.assertEqual(document.head[0].value, "ACME-001")
        self.assertEqual(document.totals[-1].label, "GRAND TOTAL")
        self.assertEqual(document.grand_total, Decimal("180"))
        self.assertEqual(document.template_name, "apple")

    def test_build_quote_document_rejects_discount_larger_than_subtotal(self) -> None:
        items = [QuoteItem("Pump", "Industrial pump", "pcs", Decimal("1"), Decimal("100"))]
        with self.assertRaises(ValidationError):
            build_quote_document(QuoteMeta(customer_name="Acme"), items, Decimal("120"))


if __name__ == "__main__":
    unittest.main()
