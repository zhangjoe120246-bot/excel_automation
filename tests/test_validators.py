import unittest
from decimal import Decimal

from app.exceptions import ValidationError
from app.validators import parse_date, validate_items, validate_meta


class ValidatorTests(unittest.TestCase):
    def test_validate_meta_requires_customer_name(self) -> None:
        with self.assertRaises(ValidationError):
            validate_meta({"customer_name": ""})

    def test_validate_items_returns_quote_items(self) -> None:
        items = validate_items(
            [
                {
                    "Product Name": "Pump",
                    "Specification": "IP-200",
                    "Unit": "pcs",
                    "Quantity": "2",
                    "Unit Price": "100",
                    "Remark": "",
                }
            ]
        )
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].line_total, Decimal("200"))

    def test_validate_items_rejects_bad_numbers(self) -> None:
        with self.assertRaises(ValidationError):
            validate_items(
                [
                    {
                        "Product Name": "Pump",
                        "Specification": "IP-200",
                        "Unit": "pcs",
                        "Quantity": "bad",
                        "Unit Price": "100",
                        "Remark": "",
                    }
                ]
            )

    def test_validate_items_rejects_duplicate_rows(self) -> None:
        with self.assertRaises(ValidationError) as context:
            validate_items(
                [
                    {
                        "_row_number": 8,
                        "Product Name": "Pump",
                        "Specification": "IP-200",
                        "Unit": "pcs",
                        "Quantity": "2",
                        "Unit Price": "100",
                        "Remark": "",
                    },
                    {
                        "_row_number": 9,
                        "Product Name": "Pump",
                        "Specification": "IP-200",
                        "Unit": "pcs",
                        "Quantity": "2",
                        "Unit Price": "100",
                        "Remark": "",
                    },
                ]
            )
        self.assertIn("重复商品行", str(context.exception))

    def test_parse_date_supports_iso(self) -> None:
        self.assertEqual(parse_date("2026-03-11").isoformat(), "2026-03-11")


if __name__ == "__main__":
    unittest.main()
