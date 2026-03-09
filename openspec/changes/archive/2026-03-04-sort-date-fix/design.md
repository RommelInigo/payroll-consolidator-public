## Context

The consolidated workbook is rebuilt from employee sheets by extracting per-column segments, grouping segments by the pay-period string found on employee header row 4, and writing one period label per group to the consolidated header row (row 4).

Today, period groups are emitted in the encounter order of segments (driven by workbook sheet order and column scan order). This produces non-chronological consolidated headers (e.g., `JUN ...` before `APR ...`). Additionally, period strings in the input may be inconsistently formatted (e.g., `JUN16-25` vs `JUN 16-25`), which leaks into the consolidated output.

Constraints:
- Input workbooks do not include a year in the period label; chronological ordering is therefore within a single calendar year.
- The consolidated output should preserve existing template structure and existing intra-period column order, while fixing the ordering of period groups and normalizing the displayed period label.

## Goals / Non-Goals

**Goals:**
- Emit consolidated period groups in chronological order (month, then start day) independent of employee sheet creation order or column encounter order.
- Normalize consolidated period header labels to a canonical representation: `MON D1-D2` (e.g., `JUN 16-25`).
- Treat equivalent period strings (e.g., `JUN16-25` and `JUN 16-25`) as the same period group after normalization.

**Non-Goals:**
- Reordering columns within a period group (employee/project ordering remains as currently encountered).
- Inferring/encoding year-aware timelines or supporting cross-year period labels.
- Changing numeric formatting, totals computation, or other consolidation behaviors unrelated to period ordering/format.

## Decisions

- **Canonical period parsing and formatting**: Introduce a single parsing/normalization step for period labels that:
  - Accepts common variants like `JUN16-25`, `JUN 16-25`, and `JUN 6-15`.
  - Extracts `month`, `start_day`, `end_day` as integers.
  - Formats canonically as `MON D1-D2` with `MON` in uppercase, a single space, and no leading zeros in day numbers.

- **Sort key for period groups**: Order pay periods by `(month_number, start_day)` derived from the parsed period label.
  - Tie-breaker: `(end_day)` if needed for determinism.
  - If a period label cannot be parsed, it is placed after parseable periods and retains its original relative order (stable ordering).

- **Where to apply normalization**: Normalize period strings at segment extraction time so:
  - Grouping is done on the canonical label (merging variants like `JUN16-25` and `JUN 16-25`).
  - The consolidated header shows the canonical label consistently.

- **Regression coverage**: Add tests that build a minimal workbook in a temp directory where:
  - Periods are encountered out of chronological order (via sheet order and/or column order).
  - At least one period uses a formatting variant (`JUN16-25`).
  - Assertions check consolidated row-4 period headers are chronological and normalized.

Alternatives considered:
- Sorting period labels lexicographically: rejected because alphabetical month order is not chronological.
- Using Excel date types: rejected because input labels are strings without explicit year.
- Normalizing only at output time: rejected because it would not merge equivalent strings during grouping.

## Risks / Trade-offs

- [Unexpected input formats] Some workbooks may use period labels outside the supported grammar (different month tokens, separators, or language) -> stable fallback (unparseable labels placed after parseable periods without crashing).
- [Ambiguous month abbreviations] Variants like `SEPT` vs `SEP` -> restrict to known tokens or map common aliases.
- [Behavior change visibility] Reordering period groups changes column positions in output compared to prior behavior -> this is the intended fix; tests lock it in.
