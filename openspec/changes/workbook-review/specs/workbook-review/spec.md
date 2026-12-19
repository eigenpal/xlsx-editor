## Purpose

Users need contextual notes and a reliable way to review changes before accepting them.

## ADDED Requirements

### Requirement: Preserved notes

A note edit SHALL preserve unrelated content and author references.

#### Scenario: Shared author

- **WHEN** a user deletes one of two notes by the same author
- **THEN** the remaining note still resolves to its original author

### Requirement: Review decisions

A decision SHALL apply only to the reviewed revision and the authorized set of changes.

#### Scenario: Stale approval

- **WHEN** the workbook changes before acceptance
- **THEN** the server requests a new comparison and commits nothing

### Requirement: Derived values

A comparison SHALL distinguish cache updates from authored changes.

#### Scenario: Recalculation

- **WHEN** an unchanged formula receives a new result
- **THEN** the comparison identifies the derived update separately

### Requirement: Shared decision history

The host SHALL record a decision only once and distinguish durable approval from workbook delivery.

#### Scenario: An interrupted projection

- **WHEN** a decision commits but a workbook update fails
- **THEN** the host reports pending delivery and retries the projection without consuming the amount again
