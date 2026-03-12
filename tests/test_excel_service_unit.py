from pathlib import Path
import shutil
import unittest
from unittest.mock import patch

from app import excel_service
from app.exceptions import ExportError
from app.models import QuoteMeta, QuoteItem
from app.quote_service import build_quote_document

try:
    from openpyxl import Workbook, load_workbook
except ImportError:  # pragma: no cover
    Workbook = None
    load_workbook = None


class ExcelServiceUnitTests(unittest.TestCase):
    def setUp(self) -> None:
        self.work_dir = Path("output") / "test_work" / self._testMethodName
        shutil.rmtree(self.work_dir, ignore_errors=True)
        self.work_dir.mkdir(parents=True, exist_ok=True)

    def tearDown(self) -> None:
        shutil.rmtree(self.work_dir, ignore_errors=True)

    def test_bootstrap_assets_copies_resource_template_without_excel_runtime(self) -> None:
        resource_template = self.work_dir / "resource" / "quote_template.xlsx"
        quote_template = self.work_dir / "templates" / "quote_template.xlsx"
        output_dir = self.work_dir / "output"
        resource_template.parent.mkdir(parents=True, exist_ok=True)
        resource_template.write_bytes(b"template-bytes")

        with (
            patch.object(excel_service, "RESOURCE_TEMPLATE_PATH", resource_template),
            patch.object(excel_service, "QUOTE_TEMPLATE_PATH", quote_template),
            patch.object(excel_service, "OUTPUT_DIR", output_dir),
            patch.object(excel_service, "create_quote_template", side_effect=AssertionError("unexpected template creation")),
        ):
            created_paths = excel_service.bootstrap_assets()

        self.assertEqual(created_paths["template"], quote_template)
        self.assertEqual(quote_template.read_bytes(), b"template-bytes")
        self.assertTrue(output_dir.exists())

    def test_create_sample_assets_reuses_existing_sample_when_not_forced(self) -> None:
        sample_path = self.work_dir / "sample.xlsx"
        sample_path.write_text("existing", encoding="utf-8")
        alias_path = sample_path.parent / "sample_quote_input_alias_layout.xlsx"
        chinese_path = sample_path.parent / "sample_quote_input_chinese_layout.xlsx"
        alias_path.write_text("alias", encoding="utf-8")
        chinese_path.write_text("chinese", encoding="utf-8")

        with (
            patch("app.excel_service.bootstrap_assets") as bootstrap_assets,
            patch("app.excel_service.create_sample_input", side_effect=AssertionError("should not recreate sample")),
            patch("app.excel_service.create_alias_layout_sample_input", side_effect=AssertionError("should not recreate alias sample")),
            patch("app.excel_service.create_chinese_layout_sample_input", side_effect=AssertionError("should not recreate chinese sample")),
        ):
            result = excel_service.create_sample_assets(sample_path, force=False)

        bootstrap_assets.assert_called_once_with()
        self.assertEqual(result, sample_path)

    def test_create_sample_assets_recreates_sample_when_forced(self) -> None:
        sample_path = self.work_dir / "sample.xlsx"
        alias_path = sample_path.parent / "sample_quote_input_alias_layout.xlsx"
        chinese_path = sample_path.parent / "sample_quote_input_chinese_layout.xlsx"

        with (
            patch("app.excel_service.bootstrap_assets") as bootstrap_assets,
            patch("app.excel_service.create_sample_input", return_value=sample_path) as create_sample_input,
            patch("app.excel_service.create_alias_layout_sample_input", return_value=alias_path) as create_alias_layout_sample_input,
            patch("app.excel_service.create_chinese_layout_sample_input", return_value=chinese_path) as create_chinese_layout_sample_input,
        ):
            result = excel_service.create_sample_assets(sample_path, force=True)

        bootstrap_assets.assert_called_once_with()
        create_sample_input.assert_called_once_with(sample_path)
        create_alias_layout_sample_input.assert_called_once_with(alias_path)
        create_chinese_layout_sample_input.assert_called_once_with(chinese_path)
        self.assertEqual(result, sample_path)

    def test_has_excel_runtime_reflects_probe_result(self) -> None:
        with patch("app.excel_service._probe_excel_runtime_error", return_value="missing runtime"):
            self.assertFalse(excel_service.has_excel_runtime())

        with patch("app.excel_service._probe_excel_runtime_error", return_value=None):
            self.assertTrue(excel_service.has_excel_runtime())

    def test_ensure_excel_runtime_raises_probe_error(self) -> None:
        with patch("app.excel_service._probe_excel_runtime_error", return_value="runtime unavailable"):
            with self.assertRaisesRegex(ExportError, "runtime unavailable"):
                excel_service.ensure_excel_runtime()

    @unittest.skipIf(Workbook is None or load_workbook is None, "openpyxl is required for fallback workbook tests")
    def test_parse_quote_input_falls_back_to_openpyxl_without_excel_runtime(self) -> None:
        workbook_path = self.work_dir / "bilingual_quote.xlsx"
        workbook = Workbook()
        quote_sheet = workbook.active
        quote_sheet.title = "报价单样表"
        quote_sheet["A5"] = "客户名称"
        quote_sheet["B5"] = "上海星河贸易有限公司"
        quote_sheet["A6"] = "客户地址"
        quote_sheet["B6"] = "上海市浦东新区张江路 188 号"
        quote_sheet["A7"] = "联系方式"
        quote_sheet["B7"] = "王经理 / 138-0000-1234"
        quote_sheet["E5"] = "报价单号"
        quote_sheet["F5"] = "Q-20260312-001"
        quote_sheet["E6"] = "生效日期"
        quote_sheet["F6"] = "2026-03-12"
        quote_sheet["E7"] = "截止日期"
        quote_sheet["F7"] = "2026-03-27"
        quote_sheet["A12"] = "序号"
        quote_sheet["B12"] = "品名 / Item"
        quote_sheet["C12"] = "规格描述 / Description"
        quote_sheet["D12"] = "数量 / Quantity"
        quote_sheet["E12"] = "单位 / Unit"
        quote_sheet["F12"] = "单价 / Unit Price"
        quote_sheet["G12"] = "金额 / Amount"
        quote_sheet["B13"] = "Rubber Hose"
        quote_sheet["C13"] = "5m long rubber hose"
        quote_sheet["D13"] = "3"
        quote_sheet["E13"] = "pcs"
        quote_sheet["F13"] = "5.50"
        quote_sheet["G13"] = "16.50"

        instructions = workbook.create_sheet("字段说明")
        instructions["A1"] = "分组"
        instructions["B1"] = "字段"
        instructions["C1"] = "说明 / 示例"
        instructions["A2"] = "商品表格"
        instructions["B2"] = "品名 / Item"
        instructions["C2"] = "商品名称"
        workbook.save(workbook_path)
        workbook.close()

        with patch("app.excel_service.has_excel_runtime", return_value=False):
            document = excel_service.parse_quote_input(workbook_path)

        self.assertEqual(document.customer_name, "上海星河贸易有限公司")
        self.assertEqual(document.head[0].value, "Q-20260312-001")
        self.assertEqual(len(document.items), 1)
        self.assertEqual(document.items[0].item_name, "Rubber Hose")

    @unittest.skipIf(Workbook is None or load_workbook is None, "openpyxl is required for fallback workbook tests")
    def test_export_quote_to_excel_falls_back_to_openpyxl_without_excel_runtime(self) -> None:
        items = [QuoteItem("Pump", "Industrial pump", "pcs", excel_service.parse_optional_decimal("2", "数量"), excel_service.parse_optional_decimal("100", "单价"))]
        meta = QuoteMeta(
            customer_name="Acme Trading",
            customer_address="188 Harbor Road",
            customer_contact="Liu Wei",
            quote_number="ACME-001",
            valid_from=None,
            valid_till=None,
            remark="Fallback export",
            source_name="sample",
        )
        document = build_quote_document(meta, items, excel_service.parse_optional_decimal("10", "折扣"), template_name="simple")

        with patch("app.excel_service.has_excel_runtime", return_value=False):
            output_path = excel_service.export_quote_to_excel(document, self.work_dir)

        self.assertTrue(output_path.exists())
        workbook = load_workbook(output_path, data_only=True)
        try:
            sheet = workbook["Quotation"]
            self.assertEqual(sheet["A6"].value, "QUOTATION")
            self.assertEqual(sheet["A8"].value, "CUSTOMER")
            self.assertEqual(sheet["A15"].value, "Pump")
        finally:
            workbook.close()


if __name__ == "__main__":
    unittest.main()
