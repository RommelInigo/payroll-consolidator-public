## MODIFIED Requirements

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
