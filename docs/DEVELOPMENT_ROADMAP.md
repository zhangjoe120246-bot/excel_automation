# Development Roadmap

## Objective

Build the first Excel automation product from `0` to a `sellable, deliverable MVP`.

This document only covers `development work`.
It does not cover sales, outreach, pricing negotiation, or customer acquisition.

Core product target:

`Excel Quote Automation Tool`

Implementation stack for the current direction:

- `pandas`
- `xlwings`
- `pdfme`

## Development Principles

- Start with one narrow workflow
- Keep each phase independently usable
- Separate business logic from UI and export code
- Prefer predictable input and output over feature breadth
- Do not add platform features before the first real delivery

## Final Definition of "Sellable"

From a development perspective, the product is sellable when:

- A non-technical user can run it
- The app can process real sample files reliably
- Common bad inputs produce readable messages
- The output looks professional enough to send directly
- The app can be packaged and handed over without code editing
- Basic usage instructions exist

## Phase 0: Product Boundary

Goal:

- Define exactly what version 1 will and will not do

Phase 0 outcome:

- Lock the technical scope of `Version 1`
- Freeze the first input and output contract
- Prevent the project from expanding too early

Version 1 product statement:

- Build one desktop tool that converts a standardized Excel source file into a formatted quotation file

Version 1 scope:

- Import one Excel source file
- Read customer and product rows
- Validate required fields
- Calculate totals
- Generate a formatted quotation Excel file
- Optionally export PDF

Version 1 input contract:

- One local Excel file selected by the user
- One worksheet only for the main workflow
- One fixed header format for version 1
- Customer information included either in fixed cells or predefined columns
- Product rows listed in tabular form

Required input fields:

- Customer name
- Product name
- Specification or model
- Quantity
- Unit price

Optional input fields:

- Unit
- Remark
- Contact person
- Quote date
- Discount

Version 1 processing contract:

- Normalize headers before validation
- Reject files with missing required columns
- Reject invalid numeric values
- Ignore fully empty product rows
- Calculate line totals
- Calculate subtotal
- Calculate final total

Version 1 output contract:

- One generated Excel quotation file
- One predictable filename format
- One consistent quotation layout
- Clear success or failure feedback
- Optional PDF file generated from the same processed quote data

Version 1 user flow:

1. Select input Excel file
2. Validate the file structure and row data
3. Generate standardized quote data
4. Export quotation Excel file
5. Optionally export quotation PDF
6. Show result message

Technical constraints for version 1:

- Desktop-first, local-only workflow
- No internet dependency required for the main workflow
- Single-user usage model
- Template-based export, not free-form document design
- Business logic must stay separate from UI code

Explicit non-goals for version 1:

- Multiple input formats
- Multiple quote templates
- Cloud sync
- Online database
- Login
- User accounts
- Dashboard
- Multi-user permissions
- Approval workflow
- CRM integration
- ERP integration
- Plugin system
- Batch processing of many files in one run
- Template designer inside the app

Definition of done for Phase 0:

- Version 1 scope is explicitly written down
- Required and optional input fields are listed
- Output files and output behavior are defined
- Non-goals are clearly separated from current goals
- The next phase can start without reopening product scope discussion

## Phase 1: Repository Foundation

Goal:

- Set up a clean project skeleton that can support gradual development

Suggested structure:

```text
excel_automation/
  README.md
  DEVELOPMENT_PLAN.md
  DEVELOPMENT_ROADMAP.md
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
  sample_data/
    sample_quote_input.xlsx
  output/
  tests/
    test_quote_service.py
    test_validators.py
  requirements.txt
```

Tasks:

- Create folders
- Create the initial Python entry point
- Add dependency file
- Decide Python version
- Add basic config handling

Done when:

- The project starts without import errors
- The folder structure matches the product boundary
- Dependencies can be installed in one step

## Phase 2: Sample Data and Template First

Goal:

- Lock the data contract before writing too much logic

Tasks:

- Design one standard input Excel file
- Define required columns
- Define optional columns
- Create one output quotation template
- Define expected totals and formatting

Recommended required columns:

- Customer name
- Product name
- Specification or model
- Quantity
- Unit price

Recommended optional columns:

- Unit
- Discount
- Remark
- Contact person
- Quote date

Done when:

- One sample input file exists
- One expected output example exists
- The team can explain what each column means

## Phase 3: Core Parsing and Validation

Goal:

- Build the data-processing engine without UI concerns

Tasks:

- Read Excel input
- Normalize headers
- Validate required columns
- Remove empty rows
- Validate numeric fields
- Standardize row data structure

Validation rules should cover:

- Missing columns
- Empty required values
- Invalid quantity
- Invalid unit price
- Duplicate or blank product rows

Done when:

- The app rejects bad files early
- Errors point to specific columns or rows
- Clean input becomes a normalized internal data structure

## Phase 4: Quote Calculation Logic

Goal:

- Turn cleaned input into quotation-ready business data

Tasks:

- Compute line totals
- Compute subtotal
- Apply discount rules if used
- Compute final total
- Prepare summary fields for export

Engineering requirements:

- Keep formulas in service code, not inside the UI
- Make calculations testable without Excel
- Avoid hardcoding template-specific cell logic into calculation logic

Done when:

- A sample file produces the correct totals
- Calculation results are reproducible
- Tests cover at least the main pricing path

## Phase 5: Excel Export

Goal:

- Produce a quotation file that looks usable in the real world

Tasks:

- Load the quote template
- Fill customer info
- Fill product rows
- Write totals
- Format numbers
- Set widths, borders, alignment if needed
- Save to a predictable file path

Output requirements:

- Chinese characters display correctly
- File names are predictable
- Existing output conflicts are handled safely
- The final file looks presentable without manual cleanup

Done when:

- One click or one command generates a polished Excel quote
- The exported file can be directly reviewed or sent

## Phase 6: PDF Export

Goal:

- Add optional PDF output without tightly coupling it to Excel export

Tasks:

- Define PDF output flow
- Reuse processed quote data
- Keep PDF generation in an isolated service
- Handle font and Chinese text rendering carefully

Design rule:

- PDF generation should depend on processed business data, not raw UI input

Done when:

- The system can generate a readable PDF from the same quote data
- PDF failure does not corrupt Excel generation

## Phase 7: Basic Desktop UI

Goal:

- Let a non-technical user operate the tool without touching code

Tasks:

- Add file picker
- Add output folder picker
- Add export buttons
- Add status and error messages
- Add simple Chinese labels

UI should remain simple:

- Select source file
- Select output folder
- Choose Excel export
- Choose PDF export if available
- Show success or failure

Done when:

- A user can complete the main workflow without opening a terminal
- Error messages are understandable to non-developers

## Phase 8: Robustness and Edge Cases

Goal:

- Make the MVP stable enough for external delivery

Tasks:

- Test with multiple input files
- Test missing columns
- Test empty rows
- Test invalid numbers
- Test duplicate items
- Test Chinese names
- Test large row counts
- Test output path conflicts
- Test file locked by another process

Error-handling expectations:

- Do not crash on common bad input
- Explain what is wrong and what the user should fix
- Avoid generating half-broken output files

Done when:

- Common failure paths are controlled
- Error messages are short and actionable
- The app behavior is predictable

## Phase 9: Packaging and Handover Readiness

Goal:

- Convert the project from a developer tool into a deliverable application

Tasks:

- Package with `PyInstaller`
- Test on a clean machine if possible
- Confirm bundled dependencies work
- Verify Excel and PDF paths
- Add a short usage guide
- Add a sample input file
- Add version naming

Handover package should include:

- Executable
- Templates
- Sample input
- Short instructions
- Output folder behavior explanation

Done when:

- The tool can be handed to a non-technical user
- They can run it without reading source code
- Packaging does not break key functionality

## Phase 10: Delivery-Grade Cleanup

Goal:

- Make the MVP safe to call version 1

Tasks:

- Remove dead code
- Clean temporary logs
- Standardize error text
- Improve startup behavior
- Add minimal version info
- Review file naming rules
- Confirm folder permissions and path handling

Done when:

- The app feels intentional rather than experimental
- The run path is simple
- Documentation matches actual behavior

## Recommended Order of Execution

Follow this order and do not skip ahead too early:

1. Define input and output contract
2. Build repository structure
3. Create sample input and template
4. Implement parsing and validation
5. Implement quote calculation
6. Implement Excel export
7. Add PDF export
8. Add simple UI
9. Harden edge cases
10. Package and prepare handover

## Milestone View

Milestone 1:

- The app can read one sample file and calculate totals correctly

Milestone 2:

- The app can export a formatted Excel quotation

Milestone 3:

- A non-technical user can use the tool through a simple UI

Milestone 4:

- The app handles common bad input safely

Milestone 5:

- The app can be packaged and delivered as version 1

## Minimal Technical Definition of Version 1

Version 1 only needs:

- One input format
- One quote template
- One main workflow
- Basic Excel export
- Optional PDF export
- Basic UI
- Good error handling

It does not need:

- Multiple templates
- Online features
- Account systems
- Workflow builder
- Analytics
- Admin panel

## Immediate Next Step

The next development step should be:

`Build the project skeleton and lock the sample input/output format before writing the full app`
