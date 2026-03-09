## 1. Baseline + Output Contract

- [x] 1.1 Update `PayrollProcessor.process()` to generate `*_consolidated.xlsx` output path
- [x] 1.2 Ensure output workbook contains only `PAYROLL CONSOLIDATION` sheet
- [x] 1.3 Replace any cross-sheet header formulas in the output template (e.g. `A1`) with static values

## 2. Employee Sheet Parsing

- [x] 2.1 Implement employee-sheet detection (skip `PAYROLL CONSOLIDATION` and non-matching sheets)
- [x] 2.2 Implement segment extraction per employee sheet (period carry-forward from row 4, project from row 5)
- [x] 2.3 Implement label-to-row lookup for employee sheets (scan column A) and value extraction per segment
- [x] 2.4 Implement cash-advance extraction from the 3 rows following the `Date` label

## 3. Consolidation Builder

- [x] 3.1 Define/validate consolidation row map for required labels (from template expectations)
- [x] 3.2 Clear existing dynamic consolidation columns in the template sheet before writing new data
- [x] 3.3 Write consolidation header rows (period grouping on row 4, employee on row 5, project on row 6)
- [x] 3.4 Populate payroll line-item values into consolidation fixed rows
- [x] 3.5 Compute and write numeric totals (TOTAL INCOME, TOTAL DEDUCTION, NET PAY) per segment

## 4. GUI + UX Updates

- [x] 4.1 Update GUI text to describe consolidation rebuild output
- [x] 4.2 Update success message to reference `*_consolidated.xlsx`

## 5. Tests

- [x] 5.1 Add tests that the output contains only `PAYROLL CONSOLIDATION`
- [x] 5.2 Add tests validating period carry-forward and header placement rules
- [x] 5.3 Add tests validating totals are numeric values (not formulas)
- [x] 5.4 Add tests for cash advances extracted from unlabeled rows after `Date`

## 6. Verification

- [x] 6.1 Run unit tests against `base.xlsx`
- [x] 6.2 Run a spot-check build against `larger data.xlsx` (sanity-check column counts and a few sample values)
