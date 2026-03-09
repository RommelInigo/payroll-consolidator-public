## Context

The current consolidation logic assumes a fixed set of payroll line labels and fixed output row numbers. In practice, input workbooks vary:

- Different templates include additional income/deduction line items (e.g., `Rate plus drive`, `Late/Hr`).
- A single employee sheet may introduce a label that does not exist on other sheets (e.g., `Meals Boracay` on `MADRID, K`).
- The cash-advance detail area differs across templates (e.g., 3 vs 5 rows after `Date`).

To remain accurate across workbooks, consolidation must derive its row layout from the workbook being processed and must be able to incorporate employee-only labels without losing data.

## Goals / Non-Goals

**Goals:**
- Build the consolidated output row layout dynamically from the input workbook's `PAYROLL CONSOLIDATION` template sheet.
- Insert additional rows for payroll labels found in employee sheets that are not present in the template.
- For every segment and every payroll label row in the output layout, write a numeric value:
  - If the label is missing on the employee sheet, write `0.0` (displayed as `0.00`).
  - If the label exists on the employee sheet but the value cell is blank, write `0.0`.
- Derive the cash-advance detail row count from the template so templates with different counts consolidate correctly.
- Compute totals numerically using the dynamically discovered income/deduction sections so newly inserted labels contribute correctly.

**Non-Goals:**
- Normalizing or renaming label text across workbooks (e.g., mapping `Withholding Tax` vs `Witholding Tax`).
- Building a fully generic payroll schema or rules engine.
- Preserving every aspect of template formatting (the current processor already applies consistent fonts/borders/number formats rather than cloning full style grids).

## Decisions

### Use a template-driven row layout (baseline) and extend it from employees

Decision: Treat the input workbook's `PAYROLL CONSOLIDATION` column A as the baseline ordering and sectioning for output rows, then extend it by inserting new rows for labels observed in employee sheets but absent from the template.

Alternatives considered:
- Fully normalized output (ignore the template). Rejected because output would differ substantially from expected payroll templates.
- Append all unknown labels at the bottom in an "Extras" section. Rejected because it hides where a label belongs (income vs deduction) and complicates totals.

### Categorize inserted labels by anchor position in the employee sheet

Decision: Categorize an "extra" label as income or deduction based on its position relative to anchors in the employee sheet:

- If the label appears between `Basic Pay` (start of payroll block) and `TOTAL INCOME` (exclusive), treat it as income and insert it before `TOTAL INCOME`.
- If the label appears between `TOTAL INCOME` and `TOTAL DEDUCTION` (exclusive), treat it as deduction and insert it before `TOTAL DEDUCTION`.

Within each section, keep insertion order stable by using the earliest observed row index across all employee sheets (tie-breaker: label text).

Alternatives considered:
- Maintain a global hard-coded income/deduction label list. Rejected because the point of the change is to avoid hard-coded mappings.
- Alphabetical ordering. Rejected because it often produces an unfamiliar payroll ordering.

### Derive cash-advance detail row count from the template using placeholder rows

Decision: Determine how many cash-advance detail rows exist in the template by scanning downward from the `Date` row and counting consecutive rows where:

- Column A is blank, and
- At least one of the early segment columns (starting at column B) contains a numeric placeholder (commonly `0`) or a formula.

Stop counting when a labeled anchor is reached (e.g., `TOTAL DEDUCTION`) or when a blank row provides no placeholders.

Rationale: In observed workbooks, base-style templates expose 3 cash-advance rows with placeholders, while other templates expose 5 rows; additional blank spacing rows should not be treated as data rows.

### Compute totals from discovered sections

Decision: Compute `TOTAL INCOME` and `TOTAL DEDUCTION` using the discovered label rows in their respective sections rather than a fixed list.

- `TOTAL INCOME`: sum all numeric line-item rows in the income section.
- `TOTAL DEDUCTION`: sum all numeric line-item rows in the deduction section, plus cash-advance detail rows.
- `NET PAY`: `TOTAL INCOME - TOTAL DEDUCTION`.

This keeps totals correct when new labels are inserted.

## Risks / Trade-offs

- [Unexpected labels in employee sheets] → Mitigation: restrict discovery to the employee payroll block anchored by `Basic Pay` and the totals anchors; ignore unrelated header/title rows.
- [Ambiguous label placement if anchors missing] → Mitigation: fall back to template sectioning; if a label cannot be categorized reliably, place it before `TOTAL INCOME` by default and record an actionable error in logs/UI if needed.
- [Templates with unusual placeholder patterns] → Mitigation: keep cash-advance row inference conservative (only rows with placeholders count) and cover multiple templates with regression tests.
- [Existing tests assert fixed row numbers] → Mitigation: keep base workbook behavior unchanged when no extra labels exist; new tests should locate rows by label text instead of hard-coded row indices where feasible.
