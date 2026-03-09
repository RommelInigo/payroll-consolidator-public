## Context

`payroll_processor.py` currently reads the input workbook in formula mode and computes consolidated totals by summing numeric line-item cells. This is reliable when employee line items are literals, but it undercounts when a line item is formula-backed because formula-mode values are strings and are excluded by numeric-only summation logic.

The change must preserve current output contracts: one consolidated sheet, deterministic row layout, and numeric-literal totals in output (`TOTAL INCOME`, `TOTAL DEDUCTION`, `NET PAY`).

## Goals / Non-Goals

**Goals:**
- Treat formula-backed employee line-item cells as usable payroll inputs for consolidation and totals.
- Keep totals independent from employee total-row formulas (`TOTAL INCOME`, `TOTAL DEDUCTION`, `NET PAY`).
- Add regression tests that prove line-item formula robustness and numeric-literal output totals.

**Non-Goals:**
- Implementing an Excel formula engine inside the app.
- Renaming or normalizing payroll labels.
- Changing output layout or formatting behavior beyond current contracts.

## Decisions

### Read formula source and effective value source separately

Decision: load the input workbook in two views:
- formula/source view for labels, structure, and formula detection
- data-only view for cached formula results

Rationale: openpyxl does not evaluate formulas. Using the data-only workbook allows reuse of Excel-cached numeric results when available, while source view keeps layout and label scanning unchanged.

Alternatives considered:
- Evaluate formulas in Python. Rejected due to complexity and incompatibility with Excel-only functions.
- Keep formula-mode only and ignore formulas. Rejected because it silently drops valid payroll values.

### Introduce an effective numeric value resolver for payroll cells

Decision: centralize payroll numeric extraction in a helper that resolves values in this order:
1. numeric literal from source cell
2. cached numeric value from corresponding data-only cell when source cell is a formula
3. fallback `0.0` when value is missing, blank, non-numeric, or formula has no cached numeric result

Rationale: a single resolver keeps behavior consistent across dynamic/static row writing and totals computation, and aligns with existing default-to-`0.0` behavior for missing values.

Alternatives considered:
- Fail hard on uncached formulas. Rejected to avoid breaking existing loose-input workflows.

### Keep totals derived from line items, never employee total rows

Decision: preserve totals computation from line-item sections only, but feed it resolved effective numeric values so formula-backed items are included.

Rationale: employee total-row formulas may be stale, missing cached values, or use workbook-specific expressions. Line-item-based totals remain deterministic and template-agnostic.

Alternatives considered:
- Trust employee `TOTAL INCOME` / `TOTAL DEDUCTION` cells directly. Rejected as less robust.

## Risks / Trade-offs

- [Stale cached formula results in data-only view] -> Mitigation: keep totals line-item-based and document that uncached/non-numeric formula results resolve to `0.0`.
- [Dual-workbook read increases memory use] -> Mitigation: retain current in-memory approach and limit new lookups to payroll rows/segment columns.
- [Behavioral ambiguity for formula errors (`#VALUE!`, etc.)] -> Mitigation: treat non-numeric effective values as `0.0` consistently with existing blank/missing defaults.
