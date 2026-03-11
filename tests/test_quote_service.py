from decimal import Decimal
import unittest

from app.exceptions import ValidationError
from app.models import QuoteItem, QuoteMeta
from app.quote_service import build_quote_document, calculate_subtotal


class QuoteServiceTests(unittest.TestCase):
    def test_calculate_subtotal(self) -> None:
        items = [
            QuoteItem("Pump", "IP-200", "pcs", Decimal("2"), Decimal("100")),
            QuoteItem("Valve", "PV-55", "pcs", Decimal("1"), Decimal("50")),
        ]
        self.assertEqual(calculate_subtotal(items), Decimal("250"))

    def test_build_quote_document_with_discount(self) -> None:
        items = [QuoteItem("Pump", "IP-200", "pcs", Decimal("2"), Decimal("100"))]
        document = build_quote_document(QuoteMeta(customer_name="Acme"), items, Decimal("20"))
        self.assertEqual(document.subtotal, Decimal("200"))
        self.assertEqual(document.discount, Decimal("20"))
        self.assertEqual(document.total, Decimal("180"))

    def test_build_quote_document_rejects_discount_larger_than_subtotal(self) -> None:
        items = [QuoteItem("Pump", "IP-200", "pcs", Decimal("1"), Decimal("100"))]
        with self.assertRaises(ValidationError):
            build_quote_document(QuoteMeta(customer_name="Acme"), items, Decimal("120"))


if __name__ == "__main__":
    unittest.main()
