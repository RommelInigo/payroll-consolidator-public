## Purpose
Define the consolidation rebuild behavior that produces a normalized single-sheet payroll output workbook.

## Requirements

### Requirement: Build consolidated output workbook
The system SHALL generate a new Excel workbook from an input `.xlsx` payroll workbook and write it next to the input file.

#### Scenario: Output file naming
- **WHEN** the user processes an input file at `<dir>/<name>.xlsx`
- **THEN** the system writes the result to `<dir>/<name>_consolidated.xlsx`

### Requirement: Output contains only Payroll Consolidation
The system SHALL output a workbook containing exactly one worksheet named `PAYROLL CONSOLIDATION`.

#### Scenario: Single-sheet output
- **WHEN** the system completes processing successfully
- **THEN** the output workbook contains a `PAYROLL CONSOLIDATION` sheet
- **AND THEN** the output workbook contains no other sheets

### Requirement: Use input workbook as consolidation template
The system SHALL treat the input workbook as the consolidation template and use its `PAYROLL CONSOLIDATION` sheet to preserve the expected layout (headers, label placement, and formatting).

The system SHALL use the template sheet's payroll label ordering (column A) as the baseline consolidation row layout and MAY insert additional payroll label rows discovered in employee sheets.

#### Scenario: Missing template sheet
- **WHEN** the input workbook does not contain a `PAYROLL CONSOLIDATION` sheet
- **THEN** the system fails processing with a clear error indicating the missing sheet

#### Scenario: Template label ordering is the baseline
- **WHEN** the template sheet contains a payroll label ordering in column A
- **THEN** the consolidated output uses that ordering as the baseline row layout
- **AND THEN** any employee-only labels are inserted without removing template-defined labels

### Requirement: Build consolidation row layout from template and employee labels
The system SHALL derive the consolidated output row layout from the input workbook's `PAYROLL CONSOLIDATION` template sheet column A, and SHALL extend that layout with additional payroll line label rows discovered in employee sheets.

Inserted label rows SHALL be placed into the appropriate section based on their position relative to `TOTAL INCOME` and `TOTAL DEDUCTION` in the employee sheet.

#### Scenario: Employee introduces a new income label
- **WHEN** an employee sheet contains a payroll line label in column A that is not present in the template sheet's column A payroll block
- **AND WHEN** that label appears above `TOTAL INCOME` on the employee sheet
- **THEN** the system inserts a new row for that label into the consolidated output before `TOTAL INCOME`

#### Scenario: Employee introduces a new deduction label
- **WHEN** an employee sheet contains a payroll line label in column A that is not present in the template sheet's column A payroll block
- **AND WHEN** that label appears between `TOTAL INCOME` and `TOTAL DEDUCTION` on the employee sheet
- **THEN** the system inserts a new row for that label into the consolidated output before `TOTAL DEDUCTION`

#### Scenario: Cash advance detail row count derived from template
- **WHEN** the template sheet contains a `Date` label in column A
- **THEN** the system determines the number of cash advance detail rows to extract and write based on the template's cash advance placeholder rows following `Date`

### Requirement: Discover employee sheets and segments
The system SHALL treat non-consolidation worksheets as candidate employee sheets and extract payroll segments from each employee sheet.

#### Scenario: Employee sheet selection
- **WHEN** a worksheet name is not `PAYROLL CONSOLIDATION` and contains pay period headers on row 4 and project entries on row 5
- **THEN** the system treats it as an employee sheet

### Requirement: Determine segment period and project
For each employee sheet, the system SHALL treat every non-empty project cell on row 5 as a segment and infer the segment pay period from row 4 using carry-forward (blank period cells inherit the most recent non-empty period value to the left).

#### Scenario: Period carry-forward
- **WHEN** an employee sheet has `JAN 16-31` at row 4, column C and row 4, column D is blank
- **THEN** the segment in column D is assigned to `JAN 16-31`

### Requirement: Rebuild consolidation columns from segments
The system SHALL create one consolidation data column per extracted segment and populate consolidation headers from segment metadata.

#### Scenario: Consolidation headers
- **WHEN** a segment is extracted with employee name `<sheet-title>`, project `<project>`, and period `<period>`
- **THEN** the system writes `<sheet-title>` to row 5 of the segment's consolidation column
- **AND THEN** the system writes `<project>` to row 6 of the segment's consolidation column

### Requirement: Group consolidation columns by pay period
The system SHALL group consolidation columns by pay period, SHALL order pay period groups chronologically, and SHALL write the period label only once per group.

Chronological ordering SHALL be determined by:
- Month order `JAN` through `DEC`, then
- The numeric start day of the period range (ascending).

The system SHALL normalize the displayed period label in the consolidated header to a canonical format `MON D1-D2` (e.g., `JUN 16-25`).

#### Scenario: Period header placement
- **WHEN** multiple consolidation columns belong to the same pay period
- **THEN** the system writes the canonical period label to row 4 for the first column of that pay period group
- **AND THEN** the system leaves row 4 blank for subsequent columns in the same pay period group

#### Scenario: Period groups are ordered chronologically
- **WHEN** extracted segments include pay periods `JAN 1-15`, `APR 1-15`, and `JUN 6-15` in any encounter order
- **THEN** the consolidated output orders the pay period groups chronologically as `JAN 1-15`, then `APR 1-15`, then `JUN 6-15`

#### Scenario: Period label normalization
- **WHEN** an extracted segment pay period label is provided as `JUN16-25`
- **THEN** the consolidated period header label is written as `JUN 16-25`
- **AND THEN** the system treats `JUN16-25` and `JUN 16-25` as the same pay period for grouping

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

### Requirement: Extract cash advances from unlabeled rows
The system SHALL support employee sheets where cash advance detail rows are not labeled in column A.

#### Scenario: Cash advance extraction uses template row count
- **WHEN** an employee sheet contains a `Date` label in column A
- **THEN** the system treats the next `N` unlabeled rows as cash advance detail rows for each segment column
- **AND THEN** `N` is determined from the input workbook's `PAYROLL CONSOLIDATION` template layout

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

### Requirement: Fail with actionable errors
The system SHALL provide actionable errors when required structure is missing.

#### Scenario: No usable employee sheets
- **WHEN** the input workbook contains no worksheets that qualify as employee sheets
- **THEN** the system fails processing with a clear error indicating that no employee sheets were found
