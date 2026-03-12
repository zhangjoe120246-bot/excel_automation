# Development Plan

## Objective

Build a small, sellable Excel automation MVP that can be delivered to real customers within `7 to 14 days`.

Primary MVP:

`Excel Quote Automation Tool`

## Product Scope

The first version should stay narrow.

Inputs:

- One source Excel file
- Customer information
- Product rows
- Quantity, unit price, remarks

Processing:

- Read and validate the file
- Normalize row data
- Calculate totals
- Generate a formatted quotation sheet
- Optionally export a PDF version

Outputs:

- A new Excel quotation file
- Optional PDF quotation
- Clear success or error feedback

## Tech Stack

Required:

- `Python`
- `pandas`
- `xlwings`
- `pdfme`
- Local Microsoft Excel installation

Recommended:

- `Tkinter` or `CustomTkinter`
- `PyInstaller`

## Proposed Project Structure

```text
excel_automation/
  README.md
  DEVELOPMENT_PLAN.md
  SALES_PLAN.md
  app/
    main.py
    ui.py
    quote_service.py
    excel_service.py
    pdf_service.py
    validators.py
    config.py
  templates/
    quote_template.xlsx
    quote_template.json
  sample_data/
    sample_quote_input.xlsx
  output/
  tests/
    test_quote_service.py
    test_validators.py
  requirements.txt
```

## Build Phases

### Phase 1: Environment Setup

Goals:

- Create project folder structure
- Create virtual environment
- Install required dependencies
- Add `requirements.txt`

Done when:

- Project runs locally without import errors

### Phase 2: Core Quote Logic

Goals:

- Read Excel input
- Validate required columns
- Calculate totals
- Generate standardized output data

Done when:

- A sample Excel file can be converted into a clean quote result

### Phase 3: Export Layer

Goals:

- Write formatted Excel output
- Add optional PDF export
- Keep templates separate from business logic

Done when:

- User can generate one complete quotation file from sample data

### Phase 4: Simple UI

Goals:

- Add file picker
- Add export location picker
- Show validation and completion messages

Done when:

- A non-technical user can run the tool without editing code

### Phase 5: Delivery Readiness

Goals:

- Add error handling
- Test with bad input data
- Package the app
- Add short usage instructions

Done when:

- The tool can be handed to a real customer

## MVP Feature List

Must have:

- Import one Excel file
- Validate columns
- Generate quote output
- Export Excel
- Show errors clearly

Should have:

- Export PDF
- Save to selected folder
- Basic Chinese UI text

Do not add yet:

- Login
- Cloud sync
- Multi-user roles
- Online database
- Complex dashboard

## Delivery Standard

Before calling the MVP complete, check:

- The app works on real sample files
- Common input mistakes produce readable messages
- Output filenames are predictable
- Chinese characters display correctly
- Packaging works on the target machine

## Test Checklist

- Missing required columns
- Empty product rows
- Invalid numeric values
- Large file with many rows
- Duplicate items
- Chinese customer names
- Output path already exists

## 14-Day Schedule

### Days 1-2

- Set up the repository structure
- Install dependencies
- Create sample input and output expectations

### Days 3-5

- Implement Excel parsing and validation
- Implement quote calculation logic

### Days 6-7

- Export formatted Excel output
- Add a basic PDF export path

### Days 8-10

- Build a simple desktop UI
- Improve error handling

### Days 11-12

- Test with real files
- Fix edge cases

### Days 13-14

- Package the tool
- Record a demo
- Prepare for first customer delivery

## Codex Prompt Sequence

Use prompts in this order.

Prompt 1:

```text
Create a Python MVP for an Excel quotation tool in the current folder. It should read an Excel file, validate required columns, calculate totals, and export a formatted quotation Excel file. Use a clean project structure and keep business logic separate from UI.
```

Prompt 2:

```text
Add a simple desktop UI for selecting the input file and output folder. Show clear Chinese error messages and a success message when the quotation file is generated.
```

Prompt 3:

```text
Add PDF export support for the generated quotation. Keep the PDF generation logic isolated so it can be changed later without rewriting the rest of the project.
```

Prompt 4:

```text
Review this project for customer delivery readiness. Simplify the run steps, improve error handling, and prepare it to be packaged for non-technical users.
```

## Next Milestone

The immediate next milestone is:

`Build the first quote automation MVP using sample data`
