# Selldone Onboarding Case

This note records an onboarding pass using publicly available Excel import templates from the Selldone repository.

Source repository:

- https://github.com/selldone/excel

Local analysis source:

- `reference/selldone-excel`

Analyzed files:

- `Products/products-import-no-variants-small.xlsx`
- `Customers/customers-import.xlsx`

## Why these files were useful

They represent a different class of real workbook:

- Structured import sheets
- Machine-friendly columns
- Designed for bulk platform ingestion

This is different from both:

- supported quote input sheets
- final customer-facing quote templates

## What was observed

### Product import sample

The product workbook contains columns such as:

- `Category`
- `Title`
- `Image`
- `Brand`
- `SKU`
- `Price`
- `Currency`
- `Type`
- `Quantity`

This is a clear catalog or inventory import layout.

### Customer import sample

The customer workbook contains columns such as:

- `Name`
- `Phone`
- `Email`
- `Level`
- `Segments`
- `Birthday`
- `Currency`
- `Country`
- `State`
- `City`
- `Address`

This is a customer master import layout, not a quote source workbook.

## Decision

Do not treat these workbooks as generic quote input sources.

Reason:

- They do not carry one quote document worth of customer and validity metadata
- They describe master data import, not one concrete quotation request
- Supporting them would require a different workflow, likely a catalog-to-quote or CRM-to-quote mode

## Resulting repository changes

- Added a parser regression test for product-import style sheets
- Added a dedicated validation error that explains the workbook looks like a product or inventory import template

## Future path if needed

If you later want to quote directly from catalog import data, build that as a separate flow:

- import catalog workbook
- choose one customer
- select product rows
- then construct a quote document

That is a different product path from the current generic quote-input parser.
