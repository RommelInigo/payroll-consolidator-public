## 1. Tests (TDD)

- [x] 1.1 Add test helper to build minimal template + employee workbooks with configurable column-A labels and cash-advance placeholder rows
- [x] 1.2 Write failing test for inserted employee-only income label row (e.g., `Meals Boracay`) and defaulting missing/blank values to numeric `0.0`
- [x] 1.3 Write failing test for template-derived cash advance row count (e.g., 5 placeholder rows after `Date`) and defaulting missing/blank values to numeric `0.0`
- [x] 1.4 Write failing test that computed `TOTAL INCOME` / `TOTAL DEDUCTION` include dynamically inserted labels

## 2. Template Row Layout Discovery

- [x] 2.1 Implement template payroll block discovery (start at `Basic Pay`, identify anchors `TOTAL INCOME`, `TOTAL DEDUCTION`, `NET PAY`, `Cash Advances:`, `Date`)
- [x] 2.2 Implement cash-advance placeholder row count inference from the template (count consecutive unlabeled rows after `Date` with numeric/formula placeholders)

## 3. Employee Label Discovery

- [x] 3.1 Implement employee payroll block scanning and label-to-row mapping within the payroll block
- [x] 3.2 Implement union-of-labels across employees and stable insertion ordering by section (income vs deduction) using anchor-relative position

## 4. Consolidation Writing (Dynamic Rows)

- [x] 4.1 Replace static consolidation row mapping with the dynamic row layout derived from the template + inserted labels
- [x] 4.2 Write payroll line-item values by label match; if missing or blank, write numeric `0.0` and apply `#,##0.00` number format
- [x] 4.3 Update cash advance extraction/writing to use the template-derived cash advance row count

## 5. Totals (Dynamic Sections)

- [x] 5.1 Compute `TOTAL INCOME` and `TOTAL DEDUCTION` from the dynamically discovered sections and cash advance rows (no hard-coded label lists)
- [x] 5.2 Ensure totals and `NET PAY` are written as numeric literals (not formulas) and keep existing regression tests passing

## 6. Verification

- [x] 6.1 Run `python -m unittest discover -s tests -p "test_*.py"` and fix any regressions
