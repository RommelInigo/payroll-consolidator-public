## Context

The consolidator rebuilds the `PAYROLL CONSOLIDATION` sheet by scanning non-consolidation worksheets as employee sheets, extracting (period, project-column) segments, and writing one consolidation column per segment.

Two real input workbooks highlight current fragility:

- `2025 redhdyro.xlsx`: one employee sheet (`YAMSON, D`) contains periods on row 4 but has a blank project header row (row 5), so the current rule `B4 != None and B5 != None` fails and the employee is skipped.
- `larger data.xlsx`: many employee sheets do not place a project header in column B (projects can start later), so checking only `B5` misses employees.

Separately, the consolidation title is hard-coded (`2024 RHI PAYROLL DATABASE`) even though employee sheets contain the correct year in `A1`, and some templates have broken `A1` formulas (e.g. `=#REF!`).

Constraint: many sheets report `max_column = 16384` due to formatting, so iterating all columns is unnecessarily slow; header scanning should be bounded to the actually used header region.

## Goals / Non-Goals

**Goals:**

- Robustly identify employee sheets even when project headers are not in column B.
- Support employee sheets where row 5 (project names) is entirely blank by still extracting period segments.
- Bound header scanning to a small, data-driven region to avoid `XFD`-wide loops.
- Set `PAYROLL CONSOLIDATION!A1` dynamically from the input workbook, removing the hard-coded 2024 text.

**Non-Goals:**

- No change to the consolidation layout, row mapping, or totals computation beyond what is needed for robustness.
- No support for non-`.xlsx` inputs.
- No attempt to evaluate Excel formulas; continue writing numeric values.

## Decisions

1) Determine a "used header region" instead of using `sheet.max_column`

- Scan only rows 4 and 5 to discover the last relevant header column.
- Use a bounded scan (e.g. up to 200 columns) with an early-stop rule such as "after observing header content, stop after N consecutive empty columns".

Rationale:

- Real inputs use header data in the first ~30 columns, while `max_column` can be `16384` because formatting extends.
- This reduces runtime and avoids sensitivity to template formatting.

Alternatives considered:

- Iterate through `sheet.max_column` (rejected; too slow on formatted sheets).
- Hard-code a fixed column limit (rejected; might fail if a future template expands).

2) Employee sheet detection uses structure + anchors, not a single cell check

Proposed qualification:

- The sheet is not named `PAYROLL CONSOLIDATION`, AND
- Row 4 contains at least one non-empty period header cell within the used header region, AND
- EITHER row 5 contains at least one non-empty project cell within the used header region
  OR the sheet contains at least one known payroll label anchor in column A (e.g. `Basic Pay`, `Allowances`, `TOTAL INCOME`, `Date`, `NET PAY`) within the first ~20 label rows.

Rationale:

- Captures sheets where headers are shifted right.
- Allows row-5-blank employee sheets while reducing false positives.

Alternatives considered:

- Keep `B4/B5` rule (rejected; demonstrably misses employees).
- Detect by sheet name patterns (rejected; brittle).

3) Segment extraction supports two modes

- If row 5 has project headers: create segments for each non-empty project column.
- If row 5 is fully blank: create segments for each column in the used header region that has (or inherits via carry-forward) a pay period in row 4, with project name written as a blank string in the consolidation header row 6 (per user preference).

Rationale:

- Preserves current behavior when projects are present.
- Makes row-5-blank sheets contribute data rather than being ignored.

4) Consolidation `A1` title is derived from input data

- Prefer the first detected employee sheet's `A1` value if it is a non-empty literal.
- If unavailable, fall back to a safe default (or a non-formula template literal if present).

Rationale:

- Removes year hard-coding.
- Avoids copying broken formula references from templates.

## Risks / Trade-offs

- [False positives] A non-employee sheet could match period headers accidentally.
  -> Mitigation: require payroll label anchors in column A when projects are missing; keep the exclusion of `PAYROLL CONSOLIDATION`.
- [Header scanning cutoff] Early-stop logic might stop too early if there are sparse headers.
  -> Mitigation: use a generous max bound (e.g. 200) and only early-stop after observing some header content.
- [Row-5-blank semantics] Without project names, consolidation row 6 will be blank and columns may be less descriptive.
  -> Mitigation: this matches user preference; period + employee name still disambiguate.
