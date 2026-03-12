from datetime import datetime
from decimal import Decimal
import unittest

from app.exceptions import ValidationError
from app.validators import normalize_header, parse_date, parse_decimal, parse_optional_decimal, validate_items, validate_meta


class ValidatorTests(unittest.TestCase):
    def test_validate_meta_requires_customer_name(self) -> None:
        with self.assertRaises(ValidationError):
            validate_meta({"customer_name": ""})

    def test_validate_meta_supports_quotr_fields(self) -> None:
        meta = validate_meta(
            {
                "customer_name": "Acme",
                "customer_address": "Shanghai",
                "customer_contact": "Liu Wei",
                "quote_number": "ACME-001",
                "valid_from": "2026-03-12",
                "valid_till": "2026-03-26",
                "remark": "Test remark",
            }
        )
        self.assertEqual(meta.quote_number, "ACME-001")
        self.assertEqual(meta.valid_from.isoformat(), "2026-03-12")

    def test_validate_items_returns_quote_items(self) -> None:
        items = validate_items(
            [
                {
                    "Item": "Pump",
                    "Description": "Industrial pump",
                    "Unit": "pcs",
                    "Quantity": "2",
                    "Unit Price": "100",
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
                        "Item": "Pump",
                        "Description": "Industrial pump",
                        "Unit": "pcs",
                        "Quantity": "bad",
                        "Unit Price": "100",
                    }
                ]
            )

    def test_validate_items_rejects_duplicate_rows(self) -> None:
        with self.assertRaises(ValidationError) as context:
            validate_items(
                [
                    {
                        "_row_number": 11,
                        "Item": "Pump",
                        "Description": "Industrial pump",
                        "Unit": "pcs",
                        "Quantity": "2",
                        "Unit Price": "100",
                    },
                    {
                        "_row_number": 12,
                        "Item": "Pump",
                        "Description": "Industrial pump",
                        "Unit": "pcs",
                        "Quantity": "2",
                        "Unit Price": "100",
                    },
                ]
            )
        self.assertIn("重复商品行", str(context.exception))

    def test_parse_date_supports_iso(self) -> None:
        self.assertEqual(parse_date("2026-03-11").isoformat(), "2026-03-11")

    def test_parse_decimal_supports_currency_prefix_and_thousands_separator(self) -> None:
        self.assertEqual(parse_decimal("RMB 1,250.50", "单价"), Decimal("1250.50"))

    def test_normalize_header_collapses_whitespace_and_case(self) -> None:
        self.assertEqual(normalize_header("  Unit   Price  "), "unit price")

    def test_parse_optional_decimal_returns_zero_for_blank_values(self) -> None:
        self.assertEqual(parse_optional_decimal(" ", "折扣"), Decimal("0"))

    def test_parse_date_supports_datetime_and_slash_format(self) -> None:
        self.assertEqual(parse_date(datetime(2026, 3, 11, 10, 30)).isoformat(), "2026-03-11")
        self.assertEqual(parse_date("2026/03/12").isoformat(), "2026-03-12")

    def test_validate_items_skips_blank_rows_and_defaults_unit(self) -> None:
        items = validate_items(
            [
                {"Item": "", "Description": "", "Unit": "", "Quantity": "", "Unit Price": ""},
                {
                    "_row_number": 12,
                    "Item": "Pump",
                    "Description": "Industrial pump",
                    "Unit": "",
                    "Quantity": "2",
                    "Unit Price": "100",
                },
            ]
        )

        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].unit, "pcs")


if __name__ == "__main__":
    unittest.main()
