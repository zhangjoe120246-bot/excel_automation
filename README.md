# Excel Quote Automation Tool

This repository now contains a local MVP for quotation generation.

Current version: `1.0.1`

The scope is intentionally narrow:

- Read one standardized Excel input file
- Validate customer and product data
- Calculate totals and optional discount
- Export a formatted quotation Excel file
- Optionally export a PDF file
- Support a simple desktop UI for non-technical users

## Project Structure

```text
excel_automation/
  app/
    main.py
    ui.py
    config.py
    exceptions.py
    models.py
    validators.py
    quote_service.py
    excel_service.py
    pdf_service.py
  docs/
    DEVELOPMENT_PLAN.md
    DEVELOPMENT_ROADMAP.md
    SALES_PLAN.md
  sample_data/
  templates/
  tests/
  output/
  requirements.txt
```

## Input Contract

The first version uses one worksheet with fixed positions:

- `B1`: Customer Name
- `B2`: Contact Person
- `B3`: Quote Date
- `B4`: Remark
- `B5`: Discount
- Row `7`: Product table headers
- Row `8+`: Product data

Required product columns:

- `Product Name`
- `Specification`
- `Quantity`
- `Unit Price`

Optional product columns:

- `Unit`
- `Remark`

## Quick Start

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m app.main --bootstrap
python -m app.main --input sample_data\sample_quote_input.xlsx --output output
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --pdf
python -m app.main --ui
```

## Desktop UI

The UI supports:

- Chinese labels and messages
- Input file selection
- Output folder selection
- Excel export
- Optional PDF export
- Success and error feedback

## Packaging

Recommended packaging command:

```powershell
pyinstaller --name ExcelQuoteTool --onefile --windowed app\main.py
```

Keep these beside the executable for delivery:

- `templates\quote_template.xlsx`
- `sample_data\sample_quote_input.xlsx`

To clean temporary build and test artifacts before delivery:

```powershell
.\clean.ps1
```

## Tests

Run tests with:

```powershell
python -m unittest discover -s tests
```

## Notes

- The project uses local files only
- PDF export requires `reportlab`
- The app auto-creates the default template and sample input when bootstrapped
- If the target file name already exists, the app appends a suffix such as `_01`
