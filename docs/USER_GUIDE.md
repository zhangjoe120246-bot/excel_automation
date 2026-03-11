# User Guide

## Purpose

This tool converts one standardized Excel input file into a formatted quotation file.

Current version: `1.0.1`

## Before Running

- Install the project dependencies
- Run the bootstrap command once if the sample input and template do not exist

## Input File Rules

Metadata cells:

- `B1`: Customer Name
- `B2`: Contact Person
- `B3`: Quote Date
- `B4`: Remark
- `B5`: Discount

Product table:

- Header row is `7`
- Data starts at row `8`

Required product columns:

- `Product Name`
- `Specification`
- `Quantity`
- `Unit Price`

Optional product columns:

- `Unit`
- `Remark`

## CLI Usage

Generate sample assets:

```powershell
python -m app.main --bootstrap
```

Generate Excel output:

```powershell
python -m app.main --input sample_data\sample_quote_input.xlsx --output output
```

Generate Excel and PDF output:

```powershell
python -m app.main --input sample_data\sample_quote_input.xlsx --output output --pdf
```

## Desktop UI

Launch the UI:

```powershell
python -m app.main --ui
```

## Output Behavior

- Excel output file name: `{customer_name}_quotation.xlsx`
- PDF output file name: `{customer_name}_quotation.pdf`
- Files are saved into the selected output folder
- If a file with the same name already exists, the tool creates a new file with a numeric suffix

## Common Errors

- Missing required headers
- Customer name is empty
- Quantity is not numeric
- Unit price is not numeric
- Duplicate product rows exist
- Output file is locked by another program

## Packaging

Build the executable:

```powershell
.\build.ps1
```
