import importlib.util
import os
from pathlib import Path
import shutil
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from app.docx_service import export_quote_to_docx
from app.excel_service import (
    create_alias_layout_sample_input,
    create_chinese_layout_sample_input,
    create_quote_template,
    create_sample_input,
    export_quote_to_excel,
    has_excel_runtime,
    parse_quote_input,
)
from app.exceptions import ExportError, ValidationError
from app.html_service import export_quote_to_html, render_quote_html
from app.pdf_service import export_quote_to_pdf
from app.png_service import export_quote_to_png
from app.template_registry import get_template, list_templates


STACK_AVAILABLE = all(importlib.util.find_spec(name) for name in ("pandas", "xlwings", "pdfme"))
EXCEL_INTEGRATION_ENABLED = os.environ.get("RUN_EXCEL_INTEGRATION") == "1"
EXCEL_RUNTIME_AVAILABLE = EXCEL_INTEGRATION_ENABLED and STACK_AVAILABLE and has_excel_runtime()

if EXCEL_RUNTIME_AVAILABLE:
    import xlwings as xw


@unittest.skipUnless(
    EXCEL_RUNTIME_AVAILABLE,
    "Set RUN_EXCEL_INTEGRATION=1 and ensure pandas + xlwings + pdfme with a local Excel runtime are available.",
)
class ExcelServiceTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_path = Path("output") / "test_work" / self._testMethodName
        shutil.rmtree(self.temp_path, ignore_errors=True)
        self.temp_path.mkdir(parents=True, exist_ok=True)
        self.input_path = self.temp_path / "sample_quote_input.xlsx"
        self.template_path = self.temp_path / "quote_template.xlsx"
        self.output_dir = self.temp_path / "output"

    def tearDown(self) -> None:
        shutil.rmtree(self.temp_path, ignore_errors=True)

    def _create_default_assets(self) -> None:
        create_sample_input(self.input_path)
        create_quote_template(self.template_path)

    def _edit_workbook(self, path: Path, callback) -> None:
        app = xw.App(visible=False, add_book=False)
        try:
            workbook = app.books.open(str(path))
            try:
                callback(workbook.sheets[0])
                workbook.save()
            finally:
                workbook.close()
        finally:
            app.quit()

    def test_parse_and_export_quote_files(self) -> None:
        self._create_default_assets()

        document = parse_quote_input(self.input_path, template_name="apple")
        excel_path = export_quote_to_excel(document, self.output_dir, self.template_path)
        pdf_path = export_quote_to_pdf(document, self.output_dir / "sample_quote.pdf")
        html_path = export_quote_to_html(document, self.output_dir)
        docx_path = export_quote_to_docx(document, self.output_dir)
        png_path = export_quote_to_png(document, self.output_dir)

        self.assertTrue(excel_path.exists())
        self.assertTrue(pdf_path.exists())
        self.assertTrue(html_path.exists())
        self.assertTrue(docx_path.exists())
        self.assertTrue(png_path.exists())
        self.assertEqual(document.customer_name, "Acme Trading")
        self.assertEqual(len(document.items), 3)
        self.assertEqual(document.template_name, "apple")

    def test_parse_quote_input_rejects_missing_required_headers(self) -> None:
        self._create_default_assets()
        self._edit_workbook(self.input_path, lambda sheet: setattr(sheet.range("D10"), "value", "Amount"))

        with self.assertRaises(ValidationError) as context:
            parse_quote_input(self.input_path)
        self.assertIn("缺少必填表头", str(context.exception))

    def test_export_quote_to_excel_uses_unique_filename_when_output_exists(self) -> None:
        self._create_default_assets()
        document = parse_quote_input(self.input_path)

        first_path = export_quote_to_excel(document, self.output_dir, self.template_path)
        second_path = export_quote_to_excel(document, self.output_dir, self.template_path)

        self.assertTrue(first_path.exists())
        self.assertTrue(second_path.exists())
        self.assertNotEqual(first_path, second_path)
        self.assertTrue(second_path.stem.endswith("_01"))

    def test_export_quote_to_excel_handles_permission_error(self) -> None:
        self._create_default_assets()
        document = parse_quote_input(self.input_path)

        with patch("app.excel_service._save_workbook", side_effect=PermissionError):
            with self.assertRaises(ExportError) as context:
                export_quote_to_excel(document, self.output_dir, self.template_path)
        self.assertIn("无法写入输出文件", str(context.exception))

    def test_parse_quote_input_supports_chinese_customer_name(self) -> None:
        self._create_default_assets()
        self._edit_workbook(self.input_path, lambda sheet: setattr(sheet.range("B1"), "value", "上海星河贸易有限公司"))

        document = parse_quote_input(self.input_path)
        excel_path = export_quote_to_excel(document, self.output_dir, self.template_path)

        self.assertEqual(document.customer_name, "上海星河贸易有限公司")
        self.assertIn("上海星河贸易有限公司", excel_path.name)

    def test_parse_quote_input_handles_large_row_count(self) -> None:
        self._create_default_assets()

        def write_rows(sheet) -> None:
            for row_index in range(11, 211):
                sheet.range(f"A{row_index}").value = f"Item {row_index}"
                sheet.range(f"B{row_index}").value = f"Description {row_index}"
                sheet.range(f"C{row_index}").value = "pcs"
                sheet.range(f"D{row_index}").value = "2"
                sheet.range(f"E{row_index}").value = "10"

        self._edit_workbook(self.input_path, write_rows)

        document = parse_quote_input(self.input_path)
        self.assertEqual(len(document.items), 200)

    def test_parse_quote_input_supports_alias_layout_sample(self) -> None:
        alias_path = self.temp_path / "sample_quote_input_alias_layout.xlsx"
        create_alias_layout_sample_input(alias_path)

        document = parse_quote_input(alias_path)

        self.assertEqual(document.customer_name, "Acme Trading")
        self.assertEqual(document.head[0].value, "ACME-2026-001")
        self.assertEqual(len(document.items), 3)

    def test_parse_quote_input_supports_chinese_layout_sample(self) -> None:
        chinese_path = self.temp_path / "sample_quote_input_chinese_layout.xlsx"
        create_chinese_layout_sample_input(chinese_path)

        document = parse_quote_input(chinese_path)

        self.assertEqual(document.customer_name, "Acme Trading")
        self.assertEqual(len(document.items), 3)

    def test_rendered_html_uses_template_sections(self) -> None:
        self._create_default_assets()
        document = parse_quote_input(self.input_path, template_name="simple")
        html = render_quote_html(document)

        self.assertIn("QUOTATION", html)
        self.assertIn("CUSTOMER", html)
        self.assertIn("Customer Acceptance", html)

    def test_export_quote_to_docx_creates_openxml_package(self) -> None:
        self._create_default_assets()
        document = parse_quote_input(self.input_path, template_name="simple")

        docx_path = export_quote_to_docx(document, self.output_dir)

        self.assertTrue(docx_path.exists())
        with ZipFile(docx_path) as package:
            names = set(package.namelist())
            document_xml = package.read("word/document.xml").decode("utf-8")
        self.assertIn("[Content_Types].xml", names)
        self.assertIn("word/document.xml", names)
        self.assertIn("QUOTATION", document_xml)
        self.assertIn("Acme Trading", document_xml)

    def test_export_quote_to_png_writes_png_signature(self) -> None:
        self._create_default_assets()
        document = parse_quote_input(self.input_path, template_name="simple")

        png_path = export_quote_to_png(document, self.output_dir)

        self.assertTrue(png_path.exists())
        self.assertGreater(png_path.stat().st_size, 1024)
        self.assertEqual(png_path.read_bytes()[:8], b"\x89PNG\r\n\x1a\n")

    def test_template_registry_exposes_simple_and_apple(self) -> None:
        template_names = [template.name for template in list_templates()]
        self.assertEqual(template_names, ["apple", "simple"])
        self.assertEqual(get_template("apple").display_name, "Apple")


if __name__ == "__main__":
    unittest.main()
