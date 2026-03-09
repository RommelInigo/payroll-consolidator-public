## 1. Employee Sheet Discovery

- [x] 1.1 Implement a used-header-region helper that scans rows 4 and 5 and ignores trailing empty columns
- [x] 1.2 Update employee-sheet detection to use row-4 periods + (row-5 projects OR payroll label anchors in column A)
- [x] 1.3 Add test coverage for employee sheets where project headers start after column B
- [x] 1.4 Add test coverage for employee sheets with a completely blank project row (row 5)

## 2. Segment Extraction

- [x] 2.1 Update segment extraction to use the used header region instead of iterating to `sheet.max_column`
- [x] 2.2 Implement dual segmentation rules: project-based when row 5 has projects, period-only when row 5 is blank
- [x] 2.3 Ensure consolidation row 6 project name is written as blank for period-only segments

## 3. Consolidation Title (A1)

- [x] 3.1 Remove the hard-coded `2024 RHI PAYROLL DATABASE` value in the consolidation template writer
- [x] 3.2 Populate consolidation `A1` from the first discovered employee sheet's literal `A1` value
- [x] 3.3 Add a regression test asserting output `PAYROLL CONSOLIDATION!A1` matches the employee sheet title

## 4. Verification

- [x] 4.1 Run unit tests and ensure all pass
- [x] 4.2 Manually run processing for `2025 redhdyro.xlsx` and verify the previously-missed employee appears in the output
