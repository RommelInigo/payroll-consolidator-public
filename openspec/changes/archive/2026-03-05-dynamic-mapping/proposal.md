## Why

Input payroll workbooks do not share a consistent set of payroll line labels in column A. The current consolidator assumes a fixed label set and fixed output row mapping, which breaks or loses data when a workbook (or a single employee sheet) introduces additional labels such as `Meals Boracay`, or when an expected label exists but is blank.

We need consolidation to be robust to workbook-specific and employee-specific label variants while still producing a single-sheet consolidated output.

## What Changes

- Discover the consolidation row layout dynamically from the input workbook's `PAYROLL CONSOLIDATION` template sheet column A instead of using a hard-coded row map.
- Extend the discovered layout by inserting additional rows for any payroll line labels found in employee sheets that are not present in the template.
- When a payroll line label is missing from an employee sheet OR present but its value cell is blank, write `0.00` (numeric `0.0`) into the consolidated output cell for that label/segment.
- Derive cash-advance detail row count and placement from the template sheet (e.g., number of unlabeled rows between `Date` and `TOTAL DEDUCTION`) so templates with 3 or 5 cash-advance rows are both supported.
- Compute totals numerically using dynamically discovered income/deduction sections so that newly discovered labels participate correctly in totals.

## Capabilities

### New Capabilities
- (none)

### Modified Capabilities
- `payroll-consolidation-rebuild`: Consolidation row layout and label/value extraction become dynamic (template-driven + employee-driven), and missing/blank label values default to `0.00`.

## Impact

- `payroll_processor.py`: Replace static row label lists/maps with template-driven label discovery, dynamic row insertion, and dynamic totals.
- `tests/test_payroll_processor.py`: Add regression tests for dynamic labels (e.g., `Meals Boracay`) and for defaulting missing/blank values to `0.00`.
- Workbook fixtures: No new fixtures required; tests should prefer minimal in-memory workbooks for edge cases.
