from pathlib import Path
import shutil
import unittest
from unittest.mock import patch

from openpyxl import load_workbook

from app.excel_service import create_quote_template, create_sample_input, export_quote_to_excel, parse_quote_input
from app.exceptions import ExportError, ValidationError
from app.pdf_service import export_quote_to_pdf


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

        document = parse_quote_input(self.input_path)
        excel_path = export_quote_to_excel(document, self.output_dir, self.template_path)
        pdf_path = export_quote_to_pdf(document, self.output_dir / "sample_quote.pdf")

        self.assertTrue(excel_path.exists())
        self.assertTrue(pdf_path.exists())
        self.assertEqual(document.meta.customer_name, "Acme Trading")
        self.assertEqual(len(document.items), 3)

    def test_parse_quote_input_rejects_missing_required_headers(self) -> None:
        self._create_default_assets()
        workbook = load_workbook(self.input_path)
        sheet = workbook.active
        sheet["D7"] = "Amount"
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

        with patch("app.excel_service.load_workbook") as mocked_loader:
            workbook = load_workbook(self.template_path)
            mocked_loader.return_value = workbook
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

        self.assertEqual(document.meta.customer_name, "上海星河贸易有限公司")
        self.assertIn("上海星河贸易有限公司", excel_path.name)

    def test_parse_quote_input_handles_large_row_count(self) -> None:
        self._create_default_assets()
        workbook = load_workbook(self.input_path)
        sheet = workbook.active
        for row_index in range(8, 208):
            sheet.cell(row=row_index, column=1).value = f"Item {row_index}"
            sheet.cell(row=row_index, column=2).value = f"Spec-{row_index}"
            sheet.cell(row=row_index, column=3).value = "pcs"
            sheet.cell(row=row_index, column=4).value = "2"
            sheet.cell(row=row_index, column=5).value = "10"
            sheet.cell(row=row_index, column=6).value = ""
        workbook.save(self.input_path)

        document = parse_quote_input(self.input_path)
        self.assertEqual(len(document.items), 200)


if __name__ == "__main__":
    unittest.main()
