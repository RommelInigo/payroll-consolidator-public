## Purpose
Ensure payroll consolidation remains accurate when input employee worksheets vary in header placement and title values.

## Requirements

### Requirement: Discover employee sheets beyond column B
The system SHALL treat a non-`PAYROLL CONSOLIDATION` worksheet as an employee sheet when it contains pay period headers on row 4 and at least one project entry on row 5 within the worksheet's used header region.

#### Scenario: Project headers start after column B
- **WHEN** an employee worksheet has pay periods in row 4 and its first project header appears in column D (with row 5, column B blank)
- **THEN** the system treats the worksheet as an employee sheet
- **AND THEN** the system extracts segments from the non-empty project header columns

### Requirement: Discover employee sheets with blank project row
The system SHALL treat a non-`PAYROLL CONSOLIDATION` worksheet as an employee sheet even when row 5 contains no project entries, provided it contains pay period headers on row 4 within the used header region and contains recognizable payroll line labels in column A.

#### Scenario: Row 5 is blank
- **WHEN** an employee worksheet has pay periods in row 4 and row 5 contains no project entries
- **AND WHEN** column A contains a payroll label such as `Basic Pay` or `TOTAL INCOME`
- **THEN** the system treats the worksheet as an employee sheet

### Requirement: Determine a used header region for scanning
The system SHALL determine a worksheet's used header region from header rows (rows 4 and 5) and SHALL ignore trailing empty columns outside that region when discovering segments.

#### Scenario: Formatted sheets with trailing empty columns
- **WHEN** a worksheet has formatting that causes a large `max_column` but header content exists only in early columns
- **THEN** the system discovers segments only from columns in the used header region
- **AND THEN** the system does not create segments for columns that are empty in both row 4 and row 5 outside that region

### Requirement: Extract segments from project columns or period columns
For each employee sheet, the system SHALL extract payroll segments using one of the following rules:

- If the sheet contains at least one non-empty project cell on row 5 within the used header region, the system SHALL create one segment for each non-empty project cell.
- Otherwise, the system SHALL create one segment per column within the used header region that has (or inherits via carry-forward) a pay period value on row 4.

#### Scenario: Project-based segmentation
- **WHEN** an employee sheet contains `AMKOR` on row 5, column B
- **THEN** the system creates a segment for column B with project `AMKOR`

#### Scenario: Period-only segmentation
- **WHEN** an employee sheet contains pay periods on row 4 for columns B through E
- **AND WHEN** row 5 contains no project entries
- **THEN** the system creates one segment per period column within the used header region

### Requirement: Write blank project names when unknown
When a segment is created from a column that has no project name on row 5, the system SHALL write a blank project name to the consolidation header row (row 6) for that segment.

#### Scenario: Blank project header in consolidation
- **WHEN** a segment is extracted from a row-5-blank employee sheet
- **THEN** the system writes the employee name to consolidation row 5
- **AND THEN** the system writes a blank value to consolidation row 6

### Requirement: Populate consolidation title dynamically
The system SHALL populate `PAYROLL CONSOLIDATION!A1` with a dynamic title derived from the input workbook and SHALL NOT hard-code a specific year.

#### Scenario: Use employee sheet title cell
- **WHEN** the first discovered employee sheet contains a non-empty literal title in cell `A1`
- **THEN** the system writes that literal value to `PAYROLL CONSOLIDATION!A1`
