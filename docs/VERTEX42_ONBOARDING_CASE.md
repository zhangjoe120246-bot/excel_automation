# Vertex42 Onboarding Case

This note records one full onboarding pass using a publicly downloadable quotation workbook from Vertex42.

Source:

- Template page: https://www.vertex42.com/ExcelTemplates/quote-template.html
- Direct workbook URL used for local analysis: https://www.vertex42.com/Files/exclusive/quotation-template.xlsx

## Why this file was chosen

- It is a real downloadable quotation workbook, not a synthetic sample
- Its layout is visibly different from the current internal sample files
- It is useful as a stress test for the parser decision rules

## What was downloaded

Local analysis file:

- `sample_data/external/vertex42_quotation_template.xlsx`

This downloaded workbook is intentionally ignored by git and is not committed into the repository.

## Workbook structure observed

Sheet names:

- `QUOTE`
- `Help`
- `©`

Relevant content in the `QUOTE` sheet:

- A branded quotation layout with company placeholders
- Metadata fields such as `QUOTE #`, `DATE`, `CUSTOMER ID`, `VALID UNTIL`
- A customer section labeled `CUSTOMER INFO`
- An item table headed by:
  - `DESCRIPTION OF WORK`
  - `QTY`
  - `UNIT PRICE`
  - `AMOUNT`
- Formula-driven rows and presentation-focused content

## Onboarding analysis

This workbook is closer to a final quote output template than to a structured quote input source.

Why it should not be accepted by the current generic parser:

- It does not provide a stable `Item` field
- It combines description-heavy output rows with presentation content
- It contains output-side formulas and document instructions
- It is meant to be edited as a final customer-facing quote, not imported as normalized source data

## Decision

Do not add generic parser support for this workbook shape.

Reason:

- Supporting it would weaken the current input contract
- It would blur the boundary between source workbooks and finished quote templates
- The current quote model expects structured input rows, not preformatted output sheets

## Resulting repository changes

- Added a regression test to ensure Vertex42-style output templates are rejected with a clear validation error
- Ignored downloaded third-party `.xlsx` files under `sample_data/external/`

## If this layout must be supported later

Treat it as a separate import mode, not as a small alias extension.

That would require:

- A dedicated parser path
- Explicit rules for deriving canonical fields from presentation-oriented rows
- A separate decision about whether output templates are valid inputs at all
