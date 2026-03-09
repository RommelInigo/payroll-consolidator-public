## ADDED Requirements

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

## MODIFIED Requirements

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

### Requirement: Populate payroll values by labels
For each segment, the system SHALL populate the consolidation sheet's payroll rows with values extracted from the employee sheet by matching payroll line labels in column A.

If a payroll line label exists in the consolidated output row layout but the employee sheet does not contain that label, the system SHALL write a numeric `0.0` into the consolidated cell.

If a payroll line label exists in the employee sheet but its value cell is blank, the system SHALL write a numeric `0.0` into the consolidated cell.

#### Scenario: Missing or blank values default to 0.00
- **WHEN** a payroll line label exists in the consolidated output row layout
- **AND WHEN** the employee sheet value cell is blank OR the employee sheet does not contain the label
- **THEN** the system writes a numeric `0.0` to the consolidated cell for that label and segment

#### Scenario: Employee-only label row is populated for all segments
- **WHEN** the consolidated output row layout contains an inserted payroll line label discovered from an employee sheet
- **THEN** the system populates that row for every consolidated segment column
- **AND THEN** employees/segments without that label receive a numeric `0.0`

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
