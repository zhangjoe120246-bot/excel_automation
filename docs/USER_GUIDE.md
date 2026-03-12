# User Guide

## Purpose

This tool converts one standardized Excel input file into a Quotr-style quotation document and exports it to multiple formats.

Current version: `1.2.0`

## Before Running

- Install the project dependencies
- Ensure Microsoft Excel is installed locally for `xlwings`
- Run the bootstrap command once to refresh the sample input

## Input File Rules

Metadata cells:

- `B1`: Customer Name
- `B2`: Customer Address
- `B3`: Customer Contact
- `B4`: Quotation Number
- `B5`: Valid From
- `B6`: Valid Till
- `B7`: Remark
- `B8`: Discount

Item table:

- Header row is `10`
- Data starts at row `11`

Required item columns:

- `Item`
- `Description`
- `Quantity`
- `Unit Price`

Optional item columns:

- `Unit`

## CLI Usage

Refresh sample assets:

```powershell
python -m app.main --bootstrap
```

Generate Excel output:

```powershell
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --template simple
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
