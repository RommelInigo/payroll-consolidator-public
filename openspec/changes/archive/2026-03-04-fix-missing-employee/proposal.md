## Why

Some payroll workbooks (for example `2025 redhdyro.xlsx` and `larger data.xlsx`) contain employee worksheets that do not match the app's current, narrow detection rules. This causes employee sheets to be skipped and results in incomplete consolidations.

Additionally, the consolidation title in `PAYROLL CONSOLIDATION!A1` is currently hard-coded to `2024 RHI PAYROLL DATABASE`, which produces incorrect output for other years and masks broken template formulas (e.g. `=#REF!`).

## What Changes

- Detect employee sheets by scanning row 4 (period headers) and row 5 (project headers) across the used header region, instead of requiring only `B4` and `B5` to be non-empty.
- Support employee sheets with a blank project row (row 5) by still extracting segments from period columns and writing a blank project name to consolidation row 6 (per user preference).
- Limit header scanning to the actual used header region (rather than iterating to `sheet.max_column` which can be `16384` on formatted sheets) to avoid slow or inconsistent behavior.
- Populate the consolidation title (`A1`) dynamically from the input workbook (prefer the first detected employee sheet's `A1`), removing the hard-coded `2024 ...` value.

## Capabilities

### New Capabilities
- `payroll-consolidation-input-robustness`: Robustly discover employee sheets, header columns, and template header values across slightly variant payroll workbook layouts.

### Modified Capabilities
- (none)

## Impact

- `payroll_processor.py`: employee sheet detection, segment extraction, and consolidation header/title population.
- Tests: add coverage for employee sheets where project headers are not in column B and where row 5 is blank.
- No user-facing workflow changes; output remains `<name>_consolidated.xlsx`.
