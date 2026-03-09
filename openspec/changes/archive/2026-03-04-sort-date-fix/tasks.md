## 1. Regression Tests (RED)

- [x] 1.1 Add a failing test that builds a minimal workbook with employee sheets created in non-chronological period order and asserts consolidated row-4 period headers are chronological
- [x] 1.2 Add a failing test that includes an input period variant like `JUN16-25` and asserts the consolidated header normalizes it to `JUN 16-25`
- [x] 1.3 Add a failing test that verifies `JUN16-25` and `JUN 16-25` are grouped as the same pay period (period label written once for the merged group)

## 2. Period Parsing and Normalization

- [x] 2.1 Implement a period parsing function that extracts month, start day, and end day from common label variants (e.g., `JUN16-25`, `JUN 6-15`, `APR 26-30`)
- [x] 2.2 Implement canonical formatting to `MON D1-D2` with uppercase month and a single space (e.g., `JUN 16-25`)
- [x] 2.3 Define a deterministic sort key for periods: (month_number, start_day, end_day) with a stable fallback for unparseable labels

## 3. Consolidation Ordering Fix

- [x] 3.1 Normalize segment period labels before grouping so formatting variants merge into one period group
- [x] 3.2 Update period grouping to sort period groups chronologically using the period sort key while preserving within-group segment order
- [x] 3.3 Ensure the consolidated row-4 header writes the canonical period label only for the first column of each sorted group

## 4. Verification and Cleanup

- [x] 4.1 Run the full test suite and confirm new tests pass and existing tests remain green
- [x] 4.2 Spot-check output against a real consolidated workbook to confirm chronological period ordering and normalized labels
