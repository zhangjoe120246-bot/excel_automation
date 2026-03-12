# Compatibility Matrix

This matrix reflects the current parser behavior in `app/excel_service.py` and `app/input_mapping.py`.

- `analyze_quote_input()` reports one of: `supported_quote_input`, `product_import_template`, `output_template`, or `unsupported_layout`
- `parse_quote_input()` only accepts `supported_quote_input`, then still validates `customer_name`, dates, numbers, and at least one non-empty item row

## Matrix

| Workbook class | Status | Current implementation rule | Concrete examples |
| --- | --- | --- | --- |
| Canonical quote input workbook | Supported | A worksheet is accepted when the parser can directly resolve `Item`, `Description`, `Quantity`, and `Unit Price`. The original fixed metadata cells (`B1:B8`) remain supported through the fallback metadata reader. | `create_sample_input()` writes the baseline layout used by `sample_data/sample_quote_input.xlsx`. See also `docs/SUPPORTED_WORKBOOK_LAYOUTS.md` under "Standard Fixed Layout". |
| English alias quote workbook | Conditionally supported | Accepted only when one worksheet can normalize aliases back to the required canonical headers. Preferred sheet names and row-based metadata labels improve sheet selection, but they do not replace the required header mapping. | `create_alias_layout_sample_input()` and `tests/test_real_workbook_parsing.py` use `Customer Quote` with `Product Name`, `Specification`, `UOM`, `Qty`, and `Sales Price`. |
| Chinese localized quote workbook | Conditionally supported | Accepted only when Chinese metadata labels and item headers still map to the same canonical fields. Value parsing must still pass normal validators. | `create_chinese_layout_sample_input()` and `tests/test_real_workbook_parsing.py` use `报价单` with `客户名称`, `报价单号`, `品名`, `规格型号`, `数量`, and `单价`. The current validator also accepts values like `RMB 1,250.50`. |
| Final quote or output template workbook | Explicitly rejected | If the detected header row looks like an output table (`description/qty/unit price/amount`) and there is no `Item` field, the sheet is classified as `output_template` and rejected with a dedicated error. | `docs/VERTEX42_ONBOARDING_CASE.md` documents the Vertex42 `QUOTE` sheet with `DESCRIPTION OF WORK`, `QTY`, `UNIT PRICE`, and `AMOUNT`. The same shape is rejected in `tests/test_real_workbook_parsing.py`. |
| Product or inventory import workbook | Explicitly rejected | If the detected header row looks like a catalog import (`Title`/`Price`/`Quantity`) and also contains markers such as `Category`, `SKU`, `Currency`, `Type`, or `Brand`, the sheet is classified as `product_import_template` and rejected. | `docs/SELLDONE_ONBOARDING_CASE.md` documents Selldone product-import sheets. `tests/test_real_workbook_parsing.py` rejects a `products-import` sheet with `Category`, `Title`, `SKU`, `Price`, `Currency`, `Type`, and `Quantity`. |
| Partial, weak-match, or unrelated workbook | Explicitly rejected | Anything else that does not produce a complete required header mapping is rejected as `unsupported_layout` or with the sheet-specific missing-header error. There is no generic fallback parser. | `tests/test_real_workbook_parsing.py` rejects a `Customer Quote` sheet that has `Product Name`, `Qty`, and `Sales Price` but no `Description` mapping. The Selldone customer-import workbook described in `docs/SELLDONE_ONBOARDING_CASE.md` is also out of scope today; it is documented as a separate workflow rather than a supported quote-input class. |

## Practical Notes

- Header detection scans the first 30 rows and 16 columns of each sheet.
- Metadata detection scans the first 15 rows and 8 columns, with fixed-cell fallback for the original sample layout.
- Worksheet selection is score-based: required headers matter most, then optional headers, preferred quote-like sheet names, and populated metadata.

That means "conditionally supported" still requires the workbook to collapse back to the same quote model; aliases and localization are supported, but bespoke business flows are not.
