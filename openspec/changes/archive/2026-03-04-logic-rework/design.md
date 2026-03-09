## Context

The existing processor reads the `PAYROLL CONSOLIDATION` sheet and generates per-employee sheets (one sheet per employee). In the desired workflow, employee sheets are the source of truth and the system must regenerate a correct `PAYROLL CONSOLIDATION` sheet.

The input workbook (e.g. `base.xlsx`) is treated as a template: it defines the expected consolidation layout (label rows, header rows, and formatting). The output must be a separate workbook named `*_consolidated.xlsx` that contains only a rebuilt `PAYROLL CONSOLIDATION` sheet.

Constraints and observed structure:
- Employee sheets contain pay periods in row 4 (with carry-forward across blank cells) and project names in row 5.
- Employee sheets contain payroll line labels in column A, but cash-advance detail rows are typically unlabeled (values appear on rows immediately following the `Date` row).
- Employee sheets may contain formulas for totals; the consolidation output should store numeric totals without relying on formula evaluation.

## Goals / Non-Goals

**Goals:**
- Build `*_consolidated.xlsx` containing a regenerated `PAYROLL CONSOLIDATION` sheet derived from employee sheets.
- Preserve the consolidation template layout and formatting as much as possible by starting from the template sheet.
- Generate one consolidation column per (employee, project-column) segment and group columns by pay period.
- Write numeric totals (`TOTAL INCOME`, `TOTAL DEDUCTION`, `NET PAY`) computed from employee-sheet values.
- Robustly extract cash advances even when the employee sheet does not label `Cash Advance 1/2/3` in column A.

**Non-Goals:**
- Do not generate or modify per-employee sheets.
- Do not attempt to evaluate Excel formulas via external calculation engines.
- Do not support non-`.xlsx` inputs.

## Decisions

1) Use employee sheets as the data source

- Parse all worksheets except `PAYROLL CONSOLIDATION` as candidate employee sheets.
- A sheet qualifies as an employee sheet if it has a recognizable structure (period headers on row 4 and project names on row 5).

Alternatives considered:
- Use the existing `PAYROLL CONSOLIDATION` sheet as data source (rejected; it is the artifact we are rebuilding).

2) Treat the input consolidation sheet as a template, but avoid cross-sheet formulas

- Load the input workbook, keep a copy of the `PAYROLL CONSOLIDATION` sheet as the base for output formatting/labels.
- Before saving output, remove all non-consolidation sheets from the output workbook.
- Replace any cross-sheet formulas in the template header area (e.g. `A1` referencing an employee sheet) with static values.

Alternatives considered:
- Create a brand-new workbook and manually recreate formatting (rejected; high effort and error-prone).

3) Rebuild consolidation columns by segmenting employee-sheet project columns

- For each employee sheet, identify all project columns by scanning row 5 and taking every column where the cell is non-empty.
- For each project column, infer its pay period by scanning row 4 with carry-forward (if row 4 is blank, use the last non-empty period seen to the left).
- Emit one consolidation column per discovered segment:
  - Row 4: period label (only for the first column of that period group)
  - Row 5: employee short name (sheet title)
  - Row 6: project name

Column ordering:
- Period groups are ordered by first-seen order while scanning columns left-to-right across employee sheets.
- Within a period, columns are ordered by workbook sheet order, then by employee sheet left-to-right column order.

4) Extract values by label lookup; compute totals numerically

- For each employee-sheet segment, build a `label -> value` map by scanning column A for the expected labels.
- For cash advances:
  - Locate the `Date` row label; treat the next 3 rows as Cash Advance 1/2/3 values.
  - Missing rows or blank values map to empty cells in consolidation.
- Compute:
  - `TOTAL INCOME` as the sum of income line items (through `BONUS`, excluding the total row itself)
  - `TOTAL DEDUCTION` as the sum of withholding tax, statutory deductions, and cash advances
  - `NET PAY` as income minus deductions

Alternatives considered:
- Copy totals from employee-sheet formula cells (rejected; relies on cached results and differs across environments).

## Risks / Trade-offs

- [Template variance] Different input templates may have different label placements or styles. 
  -> Mitigation: use label scanning on employee sheets and a single consolidation row map; add clear errors when required labels are missing.
- [Cash advance ambiguity] Employee sheets may use more than 3 cash advance rows.
  -> Mitigation: scope to the first 3 rows after `Date` (matches consolidation layout) and document the behavior in specs.
- [Large workbooks] Workbooks with hundreds of columns can be slow to rewrite.
  -> Mitigation: minimize style writes; reuse template formatting; only write the cells that change.
