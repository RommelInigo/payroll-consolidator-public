## Why

The current app treats the `PAYROLL CONSOLIDATION` sheet as the source of truth and generates per-employee sheets, but the desired workflow is the inverse: users maintain employee sheets and need a reliable way to rebuild a correct `PAYROLL CONSOLIDATION` sheet from them.

This change is needed to produce a clean, shareable consolidation output (`*_consolidated.xlsx`) that matches the template layout while ensuring values (including totals) are consistent with what is in the employee sheets.

## What Changes

- Update the processing logic to read employee sheets in the input workbook and build a new workbook that contains only a regenerated `PAYROLL CONSOLIDATION` sheet.
- Output naming changes from `*_formatted.xlsx` to `*_consolidated.xlsx`.
- Treat the input workbook as a template for the consolidation layout (header rows and label-to-row placement), but use employee sheets as the data source.
- Compute and write numeric totals in consolidation (income, deductions, net pay) from employee-sheet line items rather than depending on Excel formula evaluation.

## Capabilities

### New Capabilities
- `payroll-consolidation-rebuild`: Rebuild the `PAYROLL CONSOLIDATION` sheet from employee sheets and write it to a standalone `*_consolidated.xlsx` output workbook.

### Modified Capabilities
- (none)

## Impact

- Core logic changes in `payroll_processor.py` (data extraction and output generation direction).
- GUI messaging in `main.py` (copy and success text) to reflect the new output.
- Tests need to validate the rebuilt consolidation contents (structure and key computed totals).
