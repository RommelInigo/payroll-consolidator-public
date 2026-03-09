## MODIFIED Requirements

### Requirement: Populate payroll values by labels
For each segment, the system SHALL populate the consolidation sheet's payroll rows with values extracted from the employee sheet by matching payroll line labels in column A.

If a payroll line label exists in the consolidated output row layout but the employee sheet does not contain that label, the system SHALL write a numeric `0.0` into the consolidated cell.

If a payroll line label exists in the employee sheet but its value cell is blank, the system SHALL write a numeric `0.0` into the consolidated cell.

If a payroll line-item value cell contains an Excel formula, the system SHALL resolve that line item using the effective numeric value for the cell (including cached formula results when available) before writing consolidation values and computing totals.

#### Scenario: Missing or blank values default to 0.00
- **WHEN** a payroll line label exists in the consolidated output row layout
- **AND WHEN** the employee sheet value cell is blank OR the employee sheet does not contain the label
- **THEN** the system writes a numeric `0.0` to the consolidated cell for that label and segment

#### Scenario: Employee-only label row is populated for all segments
- **WHEN** the consolidated output row layout contains an inserted payroll line label discovered from an employee sheet
- **THEN** the system populates that row for every consolidated segment column
- **AND THEN** employees/segments without that label receive a numeric `0.0`

#### Scenario: Formula-backed line item uses effective numeric value
- **WHEN** a payroll line-item cell on an employee sheet is an Excel formula
- **AND WHEN** the formula has an effective numeric value available from workbook data
- **THEN** the consolidated cell for that label and segment is written with that numeric value
- **AND THEN** that value participates in total computation

### Requirement: Compute totals numerically
The system SHALL write numeric totals in the consolidation sheet by computing them from extracted employee-sheet values.

#### Scenario: Totals do not depend on formula evaluation
- **WHEN** employee sheets contain formulas for `TOTAL INCOME`, `TOTAL DEDUCTION`, or `NET PAY`
- **THEN** the consolidation totals are computed from underlying line items
- **AND THEN** the consolidation totals are written as numeric values (not formulas)

#### Scenario: Totals include dynamically discovered labels
- **WHEN** the consolidated output row layout includes inserted payroll label rows
- **THEN** those inserted label values are included in the computed `TOTAL INCOME` or `TOTAL DEDUCTION` as appropriate

#### Scenario: Totals include formula-backed line items
- **WHEN** employee sheets contain formula-backed payroll line-item values used in income or deduction sections
- **THEN** consolidation uses the effective numeric line-item values to compute `TOTAL INCOME` and `TOTAL DEDUCTION`
- **AND THEN** `NET PAY` equals computed `TOTAL INCOME - TOTAL DEDUCTION` as a numeric literal
