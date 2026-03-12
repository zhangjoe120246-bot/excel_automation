# Project Status

Current status date: `2026-03-12`

Current application version: `1.2.0`

Current product state: `V1 engineering baseline complete`

## Current State

The project is no longer a generic MVP shell. It now has a stable Python codebase, a named template system, multi-format exports, workbook analysis, a desktop UI, and local reference-driven UI work based on `quotr`.

The current UI direction is:

- Left sidebar for input and export controls
- Right-side quotation stage for template preview
- Quotr-style quotation mockup instead of a generic settings panel

## Completed

- Unified quotation data model in `Quotr-style`
- Named templates: `simple`, `apple`
- Export paths for `Excel`, `PDF`, `HTML`, `DOCX`, `PNG`
- CLI support for quotation generation
- Desktop UI for non-technical usage
- Input analysis command: `--analyze-input`
- Workbook classification for:
  - supported quote input
  - output/final quote template
  - product import template
  - unsupported layouts
- Public workbook onboarding cases documented
- Compatibility matrix documented
- Test suite with default non-COM coverage and opt-in Excel integration coverage
- Git history with tagged baseline and iterative UI/reference work

## Verified

The following currently pass on the main branch:

- `python -m compileall app tests`
- `python -m unittest discover -s tests`
- `python -m pytest -q tests`

Latest known local test result:

- `unittest`: `51 ran, 12 skipped`
- `pytest`: `39 passed, 12 skipped`

Skipped cases are expected Excel/runtime-dependent cases on machines without the required local Excel runtime.

## Reference Alignment

Main UI and product reference:

- [reference/quotr-main/quotr-main](C:/Users/gg/excel_automation/reference/quotr-main/quotr-main)

Secondary workflow reference:

- [reference/Invoices-Generator](C:/Users/gg/excel_automation/reference/Invoices-Generator)

Current alignment level:

- Product structure: aligned
- Template-driven output model: aligned
- Desktop UI visual hierarchy: substantially aligned
- Exact visual reproduction of web templates: partial

## Known Limits

- Real customer workbook validation has not been completed because no real business workbook has been provided yet.
- `xlwings` export still depends on a usable local Microsoft Excel desktop runtime.
- The desktop UI is now reference-driven and usable, but it is still a desktop adaptation, not a 1:1 browser reproduction of `quotr`.
- Public sample onboarding has been done, but real commercial edge cases still depend on future client files.

## What Is Ready To Use

- Open the UI:

```powershell
.\.venv\Scripts\python -m app.main --ui
```

- Analyze an input workbook:

```powershell
.\.venv\Scripts\python -m app.main --input sample_data\sample_quote_input.xlsx --analyze-input
```

- Generate quotation outputs:

```powershell
.\.venv\Scripts\python -m app.main --input sample_data\sample_quote_input.xlsx --output output --template apple --pdf --html --docx --png
```

## Recommended Next Step

The highest-value next step is no longer generic feature expansion.

The next step should be:

1. Take one real business Excel workbook
2. Run `--analyze-input`
3. Decide whether it is:
   - directly supported
   - supportable via alias/layout extension
   - a final quote template
   - a product import sheet
4. Adapt parser rules only if the workbook belongs to the supported quote-input family

## Related Docs

- [README.md](C:/Users/gg/excel_automation/README.md)
- [docs/USER_GUIDE.md](C:/Users/gg/excel_automation/docs/USER_GUIDE.md)
- [docs/SUPPORTED_WORKBOOK_LAYOUTS.md](C:/Users/gg/excel_automation/docs/SUPPORTED_WORKBOOK_LAYOUTS.md)
- [docs/COMPATIBILITY_MATRIX.md](C:/Users/gg/excel_automation/docs/COMPATIBILITY_MATRIX.md)
- [docs/REAL_WORKBOOK_ONBOARDING.md](C:/Users/gg/excel_automation/docs/REAL_WORKBOOK_ONBOARDING.md)
- [docs/QUOTR_GAP_ANALYSIS.md](C:/Users/gg/excel_automation/docs/QUOTR_GAP_ANALYSIS.md)
