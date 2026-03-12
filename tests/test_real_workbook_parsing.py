from __future__ import annotations

from contextlib import ExitStack
from contextlib import nullcontext
from pathlib import Path
import unittest
from unittest.mock import patch

from app.excel_service import analyze_quote_input, parse_quote_input
from app.exceptions import ValidationError


def _column_number(column_name: str) -> int:
    value = 0
    for character in column_name:
        value = value * 26 + ord(character.upper()) - 64
    return value


def _cell_to_index(cell_ref: str) -> tuple[int, int]:
    letters = "".join(character for character in cell_ref if character.isalpha())
    digits = "".join(character for character in cell_ref if character.isdigit())
    return int(digits), _column_number(letters)


class FakeRange:
    def __init__(self, sheet: "FakeSheet", start: tuple[int, int], end: tuple[int, int] | None = None) -> None:
        self.sheet = sheet
        self.start = start
        self.end = end or start

    @property
    def value(self):
        row_1, col_1 = self.start
        row_2, col_2 = self.end
        values = [
            [self.sheet.cell(row_index, column_index) for column_index in range(col_1, col_2 + 1)]
            for row_index in range(row_1, row_2 + 1)
        ]
        if row_1 == row_2 and col_1 == col_2:
            return values[0][0]
        if row_1 == row_2:
            return values[0]
        if col_1 == col_2:
            return [row[0] for row in values]
        return values

    def expand(self) -> "FakeRange":
        row_1, col_1 = self.start
        max_row = row_1
        max_col = col_1

        for row_index in range(row_1, len(self.sheet.matrix) + 1):
            row_values = self.sheet.matrix[row_index - 1]
            if not any(str(row_values[column_index - 1] or "").strip() for column_index in range(col_1, len(row_values) + 1)):
                break
            max_row = row_index

        for column_index in range(col_1, len(self.sheet.matrix[0]) + 1):
            if not any(str(self.sheet.cell(row_index, column_index) or "").strip() for row_index in range(row_1, max_row + 1)):
                break
            max_col = column_index

        return FakeRange(self.sheet, self.start, (max_row, max_col))


class FakeSheet:
    def __init__(self, name: str, rows: list[list[object]]) -> None:
        width = max(len(row) for row in rows)
        self.name = name
        self.matrix = [row + [""] * (width - len(row)) for row in rows]

    def cell(self, row_index: int, column_index: int):
        if row_index <= 0 or column_index <= 0:
            return ""
        if row_index > len(self.matrix) or column_index > len(self.matrix[0]):
            return ""
        return self.matrix[row_index - 1][column_index - 1]

    def range(self, *args):
        if len(args) == 1 and isinstance(args[0], str):
            return FakeRange(self, _cell_to_index(args[0]))
        if len(args) == 1 and isinstance(args[0], tuple):
            return FakeRange(self, args[0])
        if len(args) == 2:
            return FakeRange(self, args[0], args[1])
        raise ValueError(f"Unsupported range arguments: {args}")


class FakeWorkbook:
    def __init__(self, sheets: list[FakeSheet]) -> None:
        self.sheets = sheets

    def close(self) -> None:
        return None


class FakeBooks:
    def __init__(self, workbook: FakeWorkbook) -> None:
        self.workbook = workbook

    def open(self, _path: str, read_only: bool = True) -> FakeWorkbook:
        _ = read_only
        return self.workbook


class FakeExcelApp:
    def __init__(self, workbook: FakeWorkbook) -> None:
        self.books = FakeBooks(workbook)


class FakeSeries:
    def __init__(self, payload: dict[str, object]) -> None:
        self.payload = payload

    def get(self, key: str, default: object = "") -> object:
        return self.payload.get(key, default)


class FakeDataFrame:
    def __init__(self, rows: list[list[object]], columns: list[object]) -> None:
        self.columns = columns
        self._rows = rows

    def where(self, _condition, _other):
        return self

    def notna(self):
        return self

    def iterrows(self):
        for index, row in enumerate(self._rows):
            yield index, FakeSeries({column: value for column, value in zip(self.columns, row)})


class FakePandasModule:
    @staticmethod
    def DataFrame(rows: list[list[object]], columns: list[object]) -> FakeDataFrame:
        return FakeDataFrame(rows, columns)

    @staticmethod
    def isna(value: object) -> bool:
        return value is None


class RealWorkbookParsingTests(unittest.TestCase):
    def _patch_excel_stack(self, workbook: FakeWorkbook):
        fake_app = FakeExcelApp(workbook)
        stack = ExitStack()
        stack.enter_context(patch("app.excel_service._require_excel_stack"))
        stack.enter_context(patch("app.excel_service.has_excel_runtime", return_value=True))
        stack.enter_context(
            patch(
                "app.excel_service._excel_app",
                return_value=nullcontext(fake_app),
            )
        )
        stack.enter_context(patch("app.excel_service.pd", new=FakePandasModule()))
        stack.enter_context(patch("pathlib.Path.exists", return_value=True))
        return stack

    def _parse_with_workbook(self, workbook: FakeWorkbook):
        with self._patch_excel_stack(workbook):
            return parse_quote_input(Path("customer_layout.xlsx"), template_name="apple")

    def _analyze_with_workbook(self, workbook: FakeWorkbook):
        with self._patch_excel_stack(workbook):
            return analyze_quote_input(Path("customer_layout.xlsx"))

    def test_parse_quote_input_selects_alias_layout_sheet(self) -> None:
        workbook = FakeWorkbook(
            [
                FakeSheet("Cover", [["Welcome"]]),
                FakeSheet(
                    "Customer Quote",
                    [
                        ["", "", "Customer", "Acme Trading"],
                        ["", "", "Address", "188 Harbor Road, Shanghai"],
                        ["", "", "Contact Person", "Liu Wei"],
                        ["", "", "Quote No", "ACME-2026-ALIAS"],
                        ["", "", "Quote Date", "2026-03-12"],
                        ["", "", "Valid Until", "2026-03-26"],
                        ["", "", "Discount Amount", "50"],
                        ["", "", "", ""],
                        ["", "", "", ""],
                        ["", "", "", ""],
                        ["", "Product Name", "Specification", "UOM", "Qty", "Sales Price"],
                        ["", "Industrial Pump", "5m stainless steel inline pump", "pcs", "2", "1250"],
                    ],
                ),
            ]
        )

        document = self._parse_with_workbook(workbook)

        self.assertEqual(document.customer_name, "Acme Trading")
        self.assertEqual(document.head[0].value, "ACME-2026-ALIAS")
        self.assertEqual(document.template_name, "apple")
        self.assertEqual(len(document.items), 1)

        analysis = self._analyze_with_workbook(workbook)
        self.assertTrue(analysis.is_supported)
        self.assertEqual(analysis.classification, "supported_quote_input")
        self.assertIn("Item", analysis.matched_headers)

    def test_parse_quote_input_supports_chinese_headers_and_currency_strings(self) -> None:
        workbook = FakeWorkbook(
            [
                FakeSheet(
                    "报价单",
                    [
                        ["客户名称", "上海星河贸易有限公司"],
                        ["地址", "浦东新区世纪大道 100 号"],
                        ["联系人", "张敏"],
                        ["报价单号", "SH-2026-009"],
                        ["报价日期", "2026-03-12"],
                        ["有效期至", "2026-03-26"],
                        ["折扣", "50"],
                        ["", ""],
                        ["品名", "规格型号", "单位", "数量", "单价"],
                        ["离心泵", "316 不锈钢", "台", "2", "RMB 1,250.50"],
                    ],
                )
            ]
        )

        document = self._parse_with_workbook(workbook)

        self.assertEqual(document.customer_name, "上海星河贸易有限公司")
        self.assertEqual(str(document.items[0].unit_price), "1250.50")
        self.assertEqual(str(document.grand_total), "2451.00")

    def test_parse_quote_input_reports_missing_header_mapping_clearly(self) -> None:
        workbook = FakeWorkbook(
            [
                FakeSheet(
                    "Customer Quote",
                    [
                        ["Customer", "Acme Trading"],
                        ["Quote No", "ACME-2026-ERR"],
                        ["Quote Date", "2026-03-12"],
                        ["", ""],
                        ["Product Name", "Qty", "Sales Price"],
                        ["Industrial Pump", "2", "1250"],
                    ],
                )
            ]
        )

        with self.assertRaises(ValidationError) as context:
            self._parse_with_workbook(workbook)

        message = str(context.exception)
        self.assertIn("Customer Quote", message)
        self.assertIn("Description", message)
        self.assertIn("Specification", message)

    def test_vertex42_style_quote_template_is_rejected_as_output_layout(self) -> None:
        workbook = FakeWorkbook(
            [
                FakeSheet(
                    "QUOTE",
                    [
                        ["[Company Name]", "", "", "", "", "", "", "", "", "QUOTATION"],
                        ["Phone: (000) 000-0000", "", "", "", "", "", "QUOTE #", "", "DATE"],
                        ["", "", "", "", "", "", "2034", "", "2026-03-12"],
                        ["", "", "", "", "", "", "CUSTOMER ID", "", "VALID UNTIL"],
                        ["CUSTOMER INFO", "", "", "", "", "", "Prepared By:"],
                        ["[Name]"],
                        ["[Company Name]"],
                        ["DESCRIPTION OF WORK", "", "", "", "", "QTY", "UNIT PRICE", "AMOUNT"],
                        ["Service Fee", "", "", "", "", "1", "200", "200"],
                        ["Labor: 5 hours at $75/hr", "", "", "", "", "5", "75", "375"],
                    ],
                )
            ]
        )

        with self.assertRaises(ValidationError) as context:
            self._parse_with_workbook(workbook)

        message = str(context.exception)
        self.assertIn("QUOTE", message)
        self.assertIn("最终报价模板", message)
        self.assertIn("DESCRIPTION OF WORK", message)
        self.assertIn("AMOUNT", message)

    def test_product_import_template_is_rejected_as_catalog_layout(self) -> None:
        workbook = FakeWorkbook(
            [
                FakeSheet(
                    "products-import",
                    [
                        ["Category", "Title", "Image", "Brand", "SKU", "Price", "Currency", "Type", "Quantity"],
                        ["cat1", "Sample Product 1", "https://example.com/p1.jpg", "PHILIPS", "HR1388", "120", "USD", "PHYSICAL", "10"],
                        ["cat1", "Sample Product 2", "https://example.com/p2.jpg", "PHILIPS", "HR3705", "89", "USD", "PHYSICAL", "10"],
                    ],
                )
            ]
        )

        with self.assertRaises(ValidationError) as context:
            self._parse_with_workbook(workbook)

        message = str(context.exception)
        self.assertIn("products-import", message)
        self.assertIn("商品/库存导入模板", message)
        self.assertIn("Category", message)
        self.assertIn("SKU", message)

        analysis = self._analyze_with_workbook(workbook)
        self.assertEqual(analysis.classification, "product_import_template")
        self.assertIn("Category", analysis.detected_headers)

    def test_analyze_quote_input_prefers_bilingual_quote_sheet_over_instruction_sheet(self) -> None:
        workbook = FakeWorkbook(
            [
                FakeSheet(
                    "报价单样表",
                    [
                        ["报价单样表（中文可适配模板）"],
                        ["客户信息", "", "", "", "报价头信息"],
                        ["客户名称", "上海星河贸易有限公司", "", "", "报价单号", "Q-20260312-001"],
                        ["客户地址", "上海市浦东新区张江路 188 号 12 层", "", "", "生效日期", "2026-03-12"],
                        ["联系方式", "王经理 / 138-0000-1234 / sales@example.com", "", "", "截止日期", "2026-03-27"],
                        ["", "", "", "", "折扣率", "0.05"],
                        ["", "", "", "", "备注", "以上价格含基础包装，不含现场安装。"],
                        [""],
                        ["序号", "品名 / Item", "规格描述 / Description", "数量 / Quantity", "单位 / Unit", "单价 / Unit Price", "金额 / Amount"],
                        ["1", "Rubber Hose", "5m long rubber hose", "3", "pcs", "5.50", "16.50"],
                    ],
                ),
                FakeSheet(
                    "字段说明",
                    [
                        ["分组", "字段", "说明 / 示例"],
                        ["客户信息", "客户名称", "例如：上海星河贸易有限公司"],
                        ["商品表格", "品名 / Item", "商品或服务名称"],
                    ],
                ),
            ]
        )

        analysis = self._analyze_with_workbook(workbook)

        self.assertEqual(analysis.classification, "supported_quote_input")
        self.assertEqual(analysis.sheet_name, "报价单样表")
        self.assertIn("Item", analysis.matched_headers)
        self.assertIn("Description", analysis.matched_headers)
        self.assertIn("Quantity", analysis.matched_headers)
        self.assertIn("Unit Price", analysis.matched_headers)


if __name__ == "__main__":
    unittest.main()
