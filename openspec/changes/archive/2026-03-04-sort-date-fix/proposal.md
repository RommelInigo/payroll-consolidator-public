## Why

The consolidated payroll output groups pay periods in encounter/alphabetical order instead of chronological order, making the report confusing to review and easy to misinterpret. The consolidated period labels are also inconsistently formatted (e.g., `JUN16-25` vs `JUN 16-25`).

## What Changes

- Sort pay-period groups in the consolidated output chronologically (month, then start day), instead of relying on input sheet/column encounter order.
- Normalize consolidated period header labels to a canonical format: `MON D1-D2` (e.g., `JUN 16-25`).
- Add regression tests to ensure period grouping is stable, chronological, and formatting-normalized even when input periods are encountered out of order or inconsistently spaced.

## Capabilities

### New Capabilities
- (none)

### Modified Capabilities
- `payroll-consolidation-rebuild`: require chronological ordering of period groups and canonical formatting of period header labels in the consolidated output.

## Impact

- `payroll_processor.py`: period grouping/sorting logic and period-label normalization for row-4 consolidated headers.
- `tests/test_payroll_processor.py`: new regression coverage for out-of-order and inconsistently formatted period headers.
