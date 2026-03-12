from datetime import date
from decimal import Decimal
from pathlib import Path
import shutil
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from app.docx_service import export_quote_to_docx
from app.exceptions import ExportError
from app.html_service import export_quote_to_html, render_quote_html
from app.models import QuoteItem, QuoteMeta
from app.pdf_service import _hex_to_rgb, export_quote_to_pdf
from app.png_service import _measure_layout, export_quote_to_png
from app.quote_service import build_quote_document


def build_sample_document(*, template_name: str = "simple", accept: bool = True):
    items = [
        QuoteItem("Pump", "Industrial pump", "pcs", Decimal("2"), Decimal("100")),
        QuoteItem("Valve", "Pressure valve", "pcs", Decimal("1"), Decimal("50")),
    ]
    meta = QuoteMeta(
        customer_name="Acme Trading",
        customer_address="188 Harbor Road",
        customer_contact="Liu Wei",
        quote_number="ACME-001",
        valid_from=date(2026, 3, 12),
        valid_till=date(2026, 3, 26),
        remark="Automation test remark",
        source_name="sample_quote_input",
    )
    document = build_quote_document(meta, items, Decimal("10"), template_name=template_name)
    document.accept = accept
    return document


class FakeCanvas:
    def measure_text(self, text: str, width: int, size: int, bold: bool = False, align: str = "left") -> int:
        _ = width, bold, align
        lines = max(1, text.count("\n") + 1)
        return lines * size + 8


class ExporterUnitTests(unittest.TestCase):
    def setUp(self) -> None:
        self.work_dir = Path("output") / "test_work" / self._testMethodName
        shutil.rmtree(self.work_dir, ignore_errors=True)
        self.work_dir.mkdir(parents=True, exist_ok=True)

    def tearDown(self) -> None:
        shutil.rmtree(self.work_dir, ignore_errors=True)

    def test_render_quote_html_uses_simple_template_fallback_and_omits_acceptance(self) -> None:
        html = render_quote_html(build_sample_document(template_name="missing", accept=False))

        self.assertIn("#AD132F", html)
        self.assertIn("Automation test remark", html)
        self.assertNotIn("Customer Acceptance", html)

    def test_export_quote_to_html_uses_unique_filename(self) -> None:
        document = build_sample_document()
        first_path = export_quote_to_html(document, self.work_dir)
        second_path = export_quote_to_html(document, self.work_dir)

        self.assertTrue(first_path.exists())
        self.assertTrue(second_path.exists())
        self.assertEqual(second_path.stem, f"{first_path.stem}_01")

    def test_export_quote_to_docx_omits_acceptance_section_when_disabled(self) -> None:
        document = build_sample_document(accept=False)
        docx_path = export_quote_to_docx(document, self.work_dir)
        with ZipFile(docx_path) as package:
            document_xml = package.read("word/document.xml").decode("utf-8")

        self.assertIn("Automation test remark", document_xml)
        self.assertNotIn("Customer Acceptance", document_xml)

    def test_hex_to_rgb_normalizes_hex_triplets(self) -> None:
        self.assertEqual(_hex_to_rgb("#FF8040"), [1.0, 0.502, 0.251])
        self.assertEqual(_hex_to_rgb("#FFF"), [0, 0, 0])

    def test_export_quote_to_pdf_requires_output_path(self) -> None:
        with patch("app.pdf_service.build_pdf", side_effect=AssertionError("should not be called")):
            with self.assertRaisesRegex(ExportError, "PDF output path is required"):
                export_quote_to_pdf(build_sample_document(), None)

    def test_export_quote_to_pdf_builds_expected_payload(self) -> None:
        document = build_sample_document()
        captured_payloads: list[dict[str, object]] = []

        def fake_build_pdf(pdf_document: dict[str, object], buffer) -> None:
            captured_payloads.append(pdf_document)
            buffer.write(b"%PDF-1.7\n")

        output_path = self.work_dir / "quote.pdf"
        with patch("app.pdf_service.build_pdf", side_effect=fake_build_pdf):
            first_path = export_quote_to_pdf(document, output_path)
            second_path = export_quote_to_pdf(document, output_path)

        self.assertTrue(first_path.exists())
        self.assertTrue(second_path.exists())
        self.assertEqual(second_path.stem, f"{first_path.stem}_01")

        content = captured_payloads[0]["sections"][0]["content"]
        self.assertEqual(content[0]["."], document.company.name)
        self.assertEqual(content[3]["table"][0][0][".b"], "CUSTOMER")
        self.assertIn("Customer Acceptance", [entry[".b"] for entry in content if ".b" in entry])

    def test_export_quote_to_pdf_uses_unicode_font_style_when_available(self) -> None:
        document = build_sample_document()
        document.customer[0] = "上海星河贸易有限公司"
        captured_payloads: list[dict[str, object]] = []

        def fake_build_pdf(pdf_document: dict[str, object], buffer) -> None:
            captured_payloads.append(pdf_document)
            buffer.write(b"%PDF-1.7\n")

        with (
            patch("app.pdf_service._resolve_pdf_unicode_font_family", return_value="ExcelAutomationCJK"),
            patch("app.pdf_service.build_pdf", side_effect=fake_build_pdf),
        ):
            export_quote_to_pdf(document, self.work_dir / "unicode.pdf")

        self.assertEqual(captured_payloads[0]["style"]["f"], "ExcelAutomationCJK")
        customer_cell = captured_payloads[0]["sections"][0]["content"][3]["table"][1][0]
        self.assertEqual(customer_cell["style"]["f"], "ExcelAutomationCJK")

    def test_export_quote_to_pdf_raises_clear_error_for_unicode_without_fonttools(self) -> None:
        document = build_sample_document()
        document.customer[0] = "上海星河贸易有限公司"

        with (
            patch("app.pdf_service._resolve_pdf_unicode_font_family", return_value=None),
            patch("app.pdf_service._has_fonttools", return_value=False),
        ):
            with self.assertRaisesRegex(ExportError, "缺少 fonttools"):
                export_quote_to_pdf(document, self.work_dir / "unicode.pdf")

    def test_measure_layout_reflects_acceptance_section(self) -> None:
        with_accept = _measure_layout(build_sample_document(accept=True), FakeCanvas(), 1240)
        without_accept = _measure_layout(build_sample_document(accept=False), FakeCanvas(), 1240)

        self.assertEqual(len(with_accept["item_heights"]), 2)
        self.assertGreater(with_accept["acceptance_height"], 0)
        self.assertEqual(without_accept["acceptance_height"], 0)
        self.assertGreater(with_accept["page_height"], without_accept["page_height"])

    def test_export_quote_to_png_uses_unique_filename(self) -> None:
        document = build_sample_document()

        def fake_draw_quote(_: object, output_path: Path) -> None:
            output_path.write_bytes(b"png")

        with patch("app.png_service._draw_quote", side_effect=fake_draw_quote) as draw_quote:
            first_path = export_quote_to_png(document, self.work_dir)
            second_path = export_quote_to_png(document, self.work_dir)

        self.assertEqual(draw_quote.call_count, 2)
        self.assertTrue(first_path.exists())
        self.assertTrue(second_path.exists())
        self.assertEqual(second_path.stem, f"{first_path.stem}_01")


if __name__ == "__main__":
    unittest.main()
