# QUOTR Gap Analysis

## Objective

Compare the current Python quotation tool with the local `quotr` reference project and define the refactor target.

Reference files used:

- [quotr README](C:/Users/gg/excel_automation/reference/quotr-main/quotr-main/README.md)
- [quotr example](C:/Users/gg/excel_automation/reference/quotr-main/quotr-main/example.php)
- [quotr core](C:/Users/gg/excel_automation/reference/quotr-main/quotr-main/quolib/quotr.php)
- [quotr simple HTML template](C:/Users/gg/excel_automation/reference/quotr-main/quotr-main/quolib/HTML/simple.php)
- [quotr simple PDF template](C:/Users/gg/excel_automation/reference/quotr-main/quotr-main/quolib/PDF/simple.php)
- [Invoices-Generator README](C:/Users/gg/excel_automation/参考/Invoices-Generator/README.md)
- [Invoices-Generator main](C:/Users/gg/excel_automation/参考/Invoices-Generator/main.py)

## What Quotr Actually Provides

`quotr` is not just a PDF generator.

Its real design value is:

- One unified quotation data model
- Multiple named templates
- One template selection step before output
- Multiple output formats from the same quotation data
- A very clear product structure around quotations, not around spreadsheets

Core quotation structure in `quotr`:

- `company`
- `head`
- `customer`
- `items`
- `totals`
- `notes`
- `accept`

Core output flow in `quotr`:

1. Set quotation data
2. Choose a template
3. Output as HTML, PDF, DOCX, or PNG

## What The Old Python MVP Looked Like

Before this refactor, the Python project was shaped around:

- One fixed Excel input
- One fixed Excel export layout
- One fixed PDF layout
- Minimal quotation model focused on `meta + items + totals`
- No named theme or template registry
- No HTML output

Main old model:

- `QuoteMeta`
- `QuoteItem`
- `QuoteDocument`

That model was enough for a narrow MVP, but it did not match `quotr` structurally.

## Main Gaps

### Gap 1: Data Model Was Too Narrow

Old project:

- Stored customer and quote metadata in one compact object
- Did not separate `company`, `head`, `customer`, `totals`, and `notes` as first-class sections

Quotr:

- Treats quotation sections as explicit, separate domains

Refactor target:

- Build a `quotr`-style quotation document in Python with:
  - company profile
  - header fields
  - customer lines
  - line items
  - totals rows
  - notes
  - acceptance section

### Gap 2: No Real Template System

Old project:

- Had one Excel layout and one PDF layout
- Could not switch styles by name

Quotr:

- Has named templates such as `simple` and `apple`
- Lets the same data render through different visual styles

Refactor target:

- Add a Python template registry
- Support named templates
- Let UI and CLI select a template

### Gap 3: Output Flow Was Format-First, Not Quote-First

Old project:

- Excel and PDF outputs were implemented as separate custom flows

Quotr:

- Builds quotation data once, then outputs it in multiple ways

Refactor target:

- Parse Excel input into one quotation document
- Reuse the same quotation document for:
  - Excel export
  - PDF export
  - HTML export
  - DOCX export
  - PNG export

### Gap 4: UI Was Missing Template Awareness

Old project:

- Let the user choose input and output only
- Did not expose template selection

Quotr:

- Makes template choice part of the main output flow

Refactor target:

- Add a template selector in the desktop UI
- Add template choice in CLI

### Gap 5: The Product Shape Was Still "Excel Tool"

Old project:

- Felt like an Excel automation utility that also exports PDF

Quotr:

- Feels like a quotation generator product first

Refactor target:

- Keep Excel as the input source
- But make the internal architecture quotation-centric rather than spreadsheet-centric

## What We Reuse From Invoices-Generator

`Invoices-Generator` is not suitable as the main reference.

It is still useful for:

- The simple `Excel -> quote data -> document output` mindset
- A lightweight batch-friendly scripting flow

We do not copy its architecture directly because:

- It is a single-script demo
- It has no template system
- It is not a full quotation product shape

## Refactor Decisions

To align this repository with `quotr` while keeping it as a Python desktop/local app:

- Use `quotr` as the main product and architecture reference
- Keep Excel input because that is central to this project
- Add `quotr`-style named templates
- Add HTML export because it is a natural part of the `quotr` output model
- Add DOCX export to match the `quotr` output family more closely
- Add PNG export for quick image-based sharing
- Keep Excel export because this product still serves Excel-heavy users
- Keep PDF export as a first-class output

## Target Architecture

Core modules after refactor:

- `app/models.py`
- `app/quote_service.py`
- `app/template_registry.py`
- `app/html_service.py`
- `app/pdf_service.py`
- `app/docx_service.py`
- `app/png_service.py`
- `app/excel_service.py`

Target flow:

1. Parse Excel input
2. Validate and normalize data
3. Build one `QuoteDocument`
4. Select named template
5. Render outputs from the same document

## Acceptance Criteria For This Refactor

This refactor is considered successful when:

- The project uses a `quotr`-style quotation data model
- The app supports more than one named template
- The same quote data can render to Excel, PDF, and HTML
- The same quote data can render to Excel, PDF, HTML, DOCX, and PNG
- Template selection is exposed in UI and CLI
- The product feels closer to a quotation generator than a one-off spreadsheet script

## Remaining Differences From Quotr

Even after the refactor, this project intentionally remains different from `quotr` in some ways:

- Python instead of PHP
- Desktop/local workflow instead of browser-first PHP rendering
- Excel input remains central

These differences are acceptable because the goal is not a line-by-line port.
The goal is a Python quotation generator shaped by `quotr`'s architecture.
