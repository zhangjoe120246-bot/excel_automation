# Excel Quote Automation Tool

This repository now follows a `Quotr-style` quotation architecture in Python.

Current version: `1.2.0`

Core stack:

- `pandas` for tabular data shaping
- `xlwings` for Excel input/output automation
- `pdfme` for PDF generation

The product shape is:

- Read one standardized Excel input file
- Build one unified quotation document
- Apply a named visual template
- Export the same quotation to Excel, PDF, HTML, DOCX, and PNG
- Support a simple desktop UI for non-technical users

## Reference Direction

This project now uses these local references:

- `quotr` as the main product and template-system reference
- `Invoices-Generator` as a lightweight Excel-to-document workflow reference

Gap analysis:

- [docs/QUOTR_GAP_ANALYSIS.md](docs/QUOTR_GAP_ANALYSIS.md)

## Project Structure

```text
excel_automation/
  app/
    main.py
    ui.py
    config.py
    exceptions.py
    messages.py
    models.py
    validators.py
    quote_service.py
    template_registry.py
    output_utils.py
    excel_service.py
    pdf_service.py
    html_service.py
    docx_service.py
    png_service.py
  docs/
  sample_data/
  templates/
  tests/
  output/
  requirements.txt
```

## Input Contract

The first worksheet uses fixed positions:

- `B1`: Customer Name
- `B2`: Customer Address
- `B3`: Customer Contact
- `B4`: Quotation Number
- `B5`: Valid From
- `B6`: Valid Till
- `B7`: Remark
- `B8`: Discount
- Row `10`: Item table headers
- Row `11+`: Item rows

Required item columns:

- `Item`
- `Description`
- `Quantity`
- `Unit Price`

Optional item columns:

- `Unit`

## Templates

Named quotation templates:

- `simple`
- `apple`

The same quote document can be rendered with different templates.

## Quick Start

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m app.main --bootstrap
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --template simple
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --template apple --pdf --html --docx --png
python -m app.main --ui
```

Requirements:

- Python environment with the packages in `requirements.txt`
- Local Microsoft Excel installation for `xlwings`

## Desktop UI

The UI supports:

- Chinese labels and messages
- Input file selection
- Output folder selection
- Template selection
- Excel export
- Optional PDF export
- Optional HTML export
- Optional DOCX export
- Optional PNG export

## Packaging

Recommended packaging command:

```powershell
.\build.ps1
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
python -m pytest -q tests
```

## Notes

- The project uses local files only
- Excel read/write is implemented with `xlwings`
- PDF export uses `pdfme`
- The app can export Excel, PDF, HTML, DOCX, and PNG from the same quotation data
- The sample input can be force-refreshed with `--bootstrap`
