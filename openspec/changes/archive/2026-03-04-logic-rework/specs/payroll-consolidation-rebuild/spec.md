## ADDED Requirements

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

#### Scenario: Missing template sheet
- **WHEN** the input workbook does not contain a `PAYROLL CONSOLIDATION` sheet
- **THEN** the system fails processing with a clear error indicating the missing sheet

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
The system SHALL group consolidation columns by pay period and write the period label only once per group.

#### Scenario: Period header placement
- **WHEN** multiple consolidation columns belong to the same pay period `<period>`
- **THEN** the system writes `<period>` to row 4 for the first column of that period group
- **AND THEN** the system leaves row 4 blank for subsequent columns in the same period group

### Requirement: Populate payroll values by labels
For each segment, the system SHALL populate the consolidation sheet's fixed rows with values extracted from the employee sheet by matching payroll line labels in column A.

#### Scenario: Missing optional values
- **WHEN** a payroll line label exists but the employee sheet value cell is blank
- **THEN** the consolidation cell for that label and segment is left blank

### Requirement: Extract cash advances from unlabeled rows
The system SHALL support employee sheets where cash advance detail rows are not labeled in column A.

#### Scenario: Cash advance extraction
- **WHEN** an employee sheet contains a `Date` label in column A
- **THEN** the system treats the next three rows as Cash Advance 1, Cash Advance 2, and Cash Advance 3 for each segment column

### Requirement: Compute totals numerically
The system SHALL write numeric totals in the consolidation sheet by computing them from extracted employee-sheet values.

#### Scenario: Totals do not depend on formula evaluation
- **WHEN** employee sheets contain formulas for `TOTAL INCOME`, `TOTAL DEDUCTION`, or `NET PAY`
- **THEN** the consolidation totals are computed from underlying line items
- **AND THEN** the consolidation totals are written as numeric values (not formulas)

### Requirement: Fail with actionable errors
The system SHALL provide actionable errors when required structure is missing.

#### Scenario: No usable employee sheets
- **WHEN** the input workbook contains no worksheets that qualify as employee sheets
- **THEN** the system fails processing with a clear error indicating that no employee sheets were found
