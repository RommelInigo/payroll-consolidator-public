## Why

Some payroll workbooks store segment line-item amounts as Excel formulas instead of numeric literals. The current processor reads employee cells without formula evaluation, so formula-backed values can be treated as non-numeric and silently excluded from totals.

## What Changes

- Add regression tests that reproduce formula-backed payroll values and verify consolidated totals remain correct numeric literals.
- Update value extraction so payroll totals are computed from effective numeric values even when employee line items are formulas.
- Keep output behavior unchanged: consolidated `TOTAL INCOME`, `TOTAL DEDUCTION`, and `NET PAY` are written as numeric literals, not formulas.

## Capabilities

### New Capabilities
- (none)

### Modified Capabilities
- `payroll-consolidation-rebuild`: Expand payroll value extraction and totals computation requirements to handle formula-backed employee line items robustly.

## Impact

- `payroll_processor.py`: formula-aware value resolution for line items used in consolidation and totals.
- `tests/test_payroll_processor.py`: new regression coverage for formula-backed line items and formula-backed employee total rows.
- OpenSpec specs under `openspec/specs/payroll-consolidation-rebuild/`: requirement/scenario updates for formula robustness.
