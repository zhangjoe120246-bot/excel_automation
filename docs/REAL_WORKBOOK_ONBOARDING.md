# Real Workbook Onboarding

Use this checklist when adapting a customer workbook to the current parser.

## Goal

Keep the existing quote model and export flow unchanged while expanding supported workbook layouts in a controlled way.

## Step 1: Compare the workbook to current support

Check these first:

- Worksheet name
- Where customer metadata is stored
- Whether labels are English or Chinese
- Which row contains the item headers
- Which aliases are used for required item fields

Current supported details are documented here:

- [SUPPORTED_WORKBOOK_LAYOUTS.md](C:/Users/gg/excel_automation/docs/SUPPORTED_WORKBOOK_LAYOUTS.md)

## Step 2: Confirm canonical mapping

Every accepted layout must still map to:

- `Item`
- `Description`
- `Quantity`
- `Unit Price`

Optional:

- `Unit`

If the workbook cannot map to those fields, do not weaken validation. Add an explicit alias or layout rule instead.

## Step 3: Add parser support upstream of the quote model

Preferred extension points:

- [input_mapping.py](C:/Users/gg/excel_automation/app/input_mapping.py)
- [excel_service.py](C:/Users/gg/excel_automation/app/excel_service.py)

Rules:

- Keep the quote document structure unchanged
- Keep export services unchanged unless the source data contract truly changes
- Prefer alias normalization over one-off workbook hacks

## Step 4: Add regression coverage

At minimum, add:

- A parser unit test using a fake workbook
- A validator test if number/date normalization changed
- An integration test only if the scenario depends on real Excel behavior

Relevant test files:

- [test_real_workbook_parsing.py](C:/Users/gg/excel_automation/tests/test_real_workbook_parsing.py)
- [test_validators.py](C:/Users/gg/excel_automation/tests/test_validators.py)
- [test_excel_service.py](C:/Users/gg/excel_automation/tests/test_excel_service.py)

## Step 5: Update sample files and docs

If a new layout is intentionally supported:

- Add or refresh a sample file under [sample_data](C:/Users/gg/excel_automation/sample_data)
- Update [sample_data/README.md](C:/Users/gg/excel_automation/sample_data/README.md)
- Update [SUPPORTED_WORKBOOK_LAYOUTS.md](C:/Users/gg/excel_automation/docs/SUPPORTED_WORKBOOK_LAYOUTS.md)
- Update [USER_GUIDE.md](C:/Users/gg/excel_automation/docs/USER_GUIDE.md) if user-facing behavior changed

## Decision Rule

Add support only when the new workbook pattern is:

- Common enough to recur
- Still compatible with the current quote model
- Explainable in one short doc section

If a workbook needs bespoke business logic, treat it as a separate adaptation path rather than silently broadening the generic parser.
