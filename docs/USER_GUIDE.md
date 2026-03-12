# User Guide

## Purpose

This tool converts supported Excel workbook layouts into one Quotr-style quotation document and exports it to multiple formats.

Current version: `1.2.0`

## Before Running

- Install the project dependencies
- Ensure Microsoft Excel is installed locally for `xlwings`
- Run the bootstrap command once to refresh the sample input files

## Input File Rules

The parser supports a small set of workbook variations while keeping one unified quote model.

Supported metadata patterns:

- Fixed cells such as `B1:B8` with labels in column `A`
- Row-based label/value pairs such as `Customer -> Acme Trading`
- English and Chinese labels for customer info, quote number, dates, remark, and discount

Supported table patterns:

- Auto-detect the worksheet instead of always using the first worksheet
- Auto-detect the header row instead of assuming row `10`
- Header aliases such as `Product Name`, `Specification`, `Qty`, `Sales Price`, `品名`, `规格型号`, `数量`, `单价`

Required item columns:

- `Item`
- `Description`
- `Quantity`
- `Unit Price`

Optional item columns:

- `Unit`

Detailed supported layouts:

- [docs/SUPPORTED_WORKBOOK_LAYOUTS.md](C:/Users/gg/excel_automation/docs/SUPPORTED_WORKBOOK_LAYOUTS.md)

## CLI Usage

Refresh sample assets:

```powershell
python -m app.main --bootstrap
```

Analyze a workbook before generating output:

```powershell
python -m app.main --input sample_data\sample_quote_input.xlsx --analyze-input
```

Bootstrap now refreshes these sample files:

- `sample_data\sample_quote_input.xlsx`
- `sample_data\sample_quote_input_alias_layout.xlsx`
- `sample_data\sample_quote_input_chinese_layout.xlsx`

Generate Excel output:

```powershell
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --template simple
```

Generate from the English alias layout sample:

```powershell
python -m app.main --input sample_data\sample_quote_input_alias_layout.xlsx --output output --template simple
```

Generate from the Chinese layout sample:

```powershell
python -m app.main --input sample_data\sample_quote_input_chinese_layout.xlsx --output output --template apple --pdf
```

Generate Excel, PDF, HTML, DOCX, and PNG output:

```powershell
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --template apple --pdf --html --docx --png
```

## Desktop UI

Launch the UI:

```powershell
python -m app.main --ui
```

## Output Behavior

- Excel output file name: `{customer_name}_{template}_quotation.xlsx`
- PDF output file name: `{customer_name}_{template}_quotation.pdf`
- HTML output file name: `{customer_name}_{template}_quotation.html`
- DOCX output file name: `{customer_name}_{template}_quotation.docx`
- PNG output file name: `{customer_name}_{template}_quotation.png`
- Files are saved into the selected output folder
- If a file with the same name already exists, the tool creates a new file with a numeric suffix

## Templates

Available templates:

- `simple`
- `apple`

## Common Errors

- Missing required headers
- Workbook layout is not recognized
- A worksheet is close to valid but still misses one or more canonical field mappings
- Customer name is empty
- Quantity is not numeric
- Unit price is not numeric
- Duplicate item rows exist
- Output file is locked by another program

## Packaging

Build the executable:

```powershell
.\build.ps1
```

Clean build and test artifacts:

```powershell
.\clean.ps1
```

## Test Notes

The Excel integration tests are opt-in. Enable them only on a machine where desktop Excel can be launched in the current user session:

```powershell
$env:RUN_EXCEL_INTEGRATION="1"
python -m unittest discover -s tests
python -m pytest -q tests
```
