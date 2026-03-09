## 1. Test Coverage (TDD)

- [x] 1.1 Add/extend workbook test helpers to create employee sheets with formula-backed line-item values and formula-backed total rows.
- [x] 1.2 Write a failing regression test showing formula-backed line-item values are included in consolidated `TOTAL INCOME`/`TOTAL DEDUCTION`/`NET PAY`.
- [x] 1.3 Write a failing regression test confirming employee total-row formulas (`TOTAL INCOME`, `TOTAL DEDUCTION`, `NET PAY`) do not drive consolidated totals.

## 2. Formula-Aware Value Resolution

- [x] 2.1 Update processing flow to keep a source workbook view and a data-only workbook view for effective value lookup.
- [x] 2.2 Implement a shared helper that resolves effective numeric payroll values (literal numeric -> cached formula numeric -> `0.0`).
- [x] 2.3 Route dynamic/static payroll row extraction and totals computation through the shared effective value resolver.

## 3. Verification

- [x] 3.1 Run targeted tests for formula robustness scenarios and ensure they pass.
- [x] 3.2 Run full regression suite (`python -m unittest discover -s tests -p "test_*.py"`) and fix any regressions.
