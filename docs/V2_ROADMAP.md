# V2 Roadmap

## Objective

Define the next development stage after `Version 1`.

`Version 1` solves one narrow workflow:

- One fixed Excel input format
- One main quotation workflow
- One quotation template
- Local desktop usage

`Version 2` should expand capability carefully without turning the product into a large platform too early.

## Why V2 Exists

`Version 1` is enough to prove the core product.

`Version 2` should exist to solve the most likely next problems:

- Different customers use different input formats
- One template is not enough for real delivery work
- Repeated manual adjustments reduce reuse
- More robust error handling is needed for production use
- Delivery becomes easier if some behavior is configurable

V2 should improve `reuse`, `stability`, and `adaptability`.

It should not become a full ERP-like system.

## V2 Product Direction

The product should remain:

- Desktop-first
- Local-first
- Single-business-workflow focused
- Template-driven

The product should expand from:

- `one quote workflow`

to:

- `a reusable quotation automation product that can support multiple customers with limited configuration`

## Main Goals of V2

- Support more than one input format
- Support more than one quotation template
- Reduce code changes for client-specific adjustments
- Improve delivery stability on real customer files
- Improve packaged-app usability

## V2 Scope

V2 should include these capability upgrades.

### 1. Configurable Input Mapping

Problem:

- Different clients use different column names and sheet structures

V2 target:

- Allow column mapping through config
- Support header aliases
- Support selecting the worksheet to parse

Examples:

- `Product Name` can map from `Product`, `Item Name`, or `Goods Name`
- `Unit Price` can map from `Price` or `Sales Price`

Done when:

- A new customer format can be adapted mostly through config instead of code edits

### 2. Multiple Quote Templates

Problem:

- One output layout is too limiting for real delivery

V2 target:

- Support multiple quotation templates
- Allow template selection in the UI
- Keep export rules separate from business logic

Done when:

- The same processed quote data can be exported through different templates

### 3. Better Validation and Error Reporting

Problem:

- Real customer files contain more inconsistent data than the sample file

V2 target:

- Show row-level and field-level validation messages
- Distinguish blocking errors from warnings
- Show suggestions for common fixes

Examples:

- Missing required columns
- Invalid quantity format
- Empty product name
- Duplicate rows
- Suspicious zero-price items

Done when:

- Users can fix bad files without developer help in common cases

### 4. Batch Processing

Problem:

- Some customers process many files repeatedly

V2 target:

- Allow multiple input files in one run
- Generate one output per file
- Provide a clear batch result summary

Done when:

- A user can process a folder of quote inputs with predictable output

### 5. Stronger Desktop UX

Problem:

- A basic UI is enough for V1, but not strong enough for repeated daily use

V2 target:

- Better Chinese UI text
- Template selector
- Recent file history
- Batch mode entry
- Validation preview before export

Done when:

- Non-technical users can complete common tasks with fewer mistakes

### 6. Packaging and Delivery Hardening

Problem:

- A packaged tool must behave predictably on customer machines

V2 target:

- Better packaged-app path handling
- Version display in UI
- Cleaner startup behavior
- Clear log or error output for support

Done when:

- Delivery and maintenance become easier across multiple customer machines

## V2 Non-Goals

V2 still should not include:

- Cloud sync
- Online database
- Multi-user account system
- Dashboard platform
- ERP replacement
- CRM replacement
- Approval workflow engine
- Browser-based SaaS rewrite
- Full template designer
- Plugin marketplace

These are possible future directions, but they should not be part of V2.

## Suggested V2 Architecture Direction

To support V2 cleanly, the codebase should move toward:

- Config-driven input parsing
- Template adapter layer for exports
- Clear separation between parsing, validation, calculation, and rendering
- Shared result model for Excel and PDF exporters

Recommended additions:

- `configs/` for customer or template mappings
- `app/template_registry.py`
- `app/mapping_service.py`
- `app/batch_service.py`
- `tests/fixtures/` for multiple client file examples

## Proposed V2 Milestones

Milestone 1:

- Add configurable column aliases and worksheet selection

Milestone 2:

- Add multiple quotation templates

Milestone 3:

- Add improved validation messages and warning system

Milestone 4:

- Add batch processing

Milestone 5:

- Polish UI and delivery behavior

## Suggested Build Order

Follow this order:

1. Refactor parsing for configurable mappings
2. Add template abstraction
3. Improve validation reporting
4. Add batch workflow
5. Improve UI and packaged delivery behavior

## When to Start V2

Do not start V2 just because the ideas are attractive.

Start V2 when at least one of these is true:

- `Version 1` has been tested with real customer files
- You already know the top repeated customization requests
- You are changing code too often for small format differences
- One template is already causing delivery friction

## Success Definition for V2

V2 is successful when:

- The same codebase can support multiple customer formats
- Most client-specific adaptation is config-level, not rewrite-level
- The app remains simple enough to deliver quickly
- The product is still narrow, understandable, and maintainable

## Immediate Next Step

The next planning step after `Version 1` should be:

`Collect real customer file differences and use them to decide which V2 capability should be built first`
