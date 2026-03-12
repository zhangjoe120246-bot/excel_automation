from pathlib import Path
import shutil
import unittest
from zipfile import ZipFile
from unittest.mock import patch
import importlib.util

from openpyxl import load_workbook

from app.docx_service import export_quote_to_docx
from app.excel_service import create_quote_template, create_sample_input, export_quote_to_excel, parse_quote_input
from app.exceptions import ExportError, ValidationError
from app.html_service import export_quote_to_html, render_quote_html
from app.pdf_service import export_quote_to_pdf
from app.png_service import export_quote_to_png
from app.template_registry import get_template, list_templates


PDF_AVAILABLE = importlib.util.find_spec("reportlab") is not None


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

    def test_parse_and_export_quote_files(self) -> None:
        self._create_default_assets()

        document = parse_quote_input(self.input_path, template_name="apple")
        excel_path = export_quote_to_excel(document, self.output_dir, self.template_path)
        html_path = export_quote_to_html(document, self.output_dir)
        docx_path = export_quote_to_docx(document, self.output_dir)
        png_path = export_quote_to_png(document, self.output_dir)

        self.assertTrue(excel_path.exists())
        self.assertTrue(html_path.exists())
        self.assertTrue(docx_path.exists())
        self.assertTrue(png_path.exists())
        self.assertEqual(document.customer_name, "Acme Trading")
        self.assertEqual(len(document.items), 3)
        self.assertEqual(document.template_name, "apple")
        if PDF_AVAILABLE:
            pdf_path = export_quote_to_pdf(document, self.output_dir / "sample_quote.pdf")
            self.assertTrue(pdf_path.exists())
        else:
            with self.assertRaises(ExportError):
                export_quote_to_pdf(document, self.output_dir / "sample_quote.pdf")

    def test_parse_quote_input_rejects_missing_required_headers(self) -> None:
        self._create_default_assets()
        workbook = load_workbook(self.input_path)
        sheet = workbook.active
        sheet["D10"] = "Amount"
        workbook.save(self.input_path)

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

        with patch("app.excel_service.Workbook") as mocked_workbook_type:
            workbook = load_workbook(self.template_path)
            mocked_workbook_type.return_value = workbook
            with patch.object(workbook, "save", side_effect=PermissionError):
                with self.assertRaises(ExportError) as context:
                    export_quote_to_excel(document, self.output_dir, self.template_path)
        self.assertIn("无法写入输出文件", str(context.exception))

    def test_parse_quote_input_supports_chinese_customer_name(self) -> None:
        self._create_default_assets()
        workbook = load_workbook(self.input_path)
        sheet = workbook.active
        sheet["B1"] = "上海星河贸易有限公司"
        workbook.save(self.input_path)

        document = parse_quote_input(self.input_path)
        excel_path = export_quote_to_excel(document, self.output_dir, self.template_path)

        self.assertEqual(document.customer_name, "上海星河贸易有限公司")
        self.assertIn("上海星河贸易有限公司", excel_path.name)

    def test_parse_quote_input_handles_large_row_count(self) -> None:
        self._create_default_assets()
        workbook = load_workbook(self.input_path)
        sheet = workbook.active
        for row_index in range(11, 211):
            sheet.cell(row=row_index, column=1).value = f"Item {row_index}"
            sheet.cell(row=row_index, column=2).value = f"Description {row_index}"
            sheet.cell(row=row_index, column=3).value = "pcs"
            sheet.cell(row=row_index, column=4).value = "2"
            sheet.cell(row=row_index, column=5).value = "10"
        workbook.save(self.input_path)

        document = parse_quote_input(self.input_path)
        self.assertEqual(len(document.items), 200)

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
