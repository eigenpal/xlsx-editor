## Purpose

Concurrent users need consistent edits, recoverable conflicts and clear ownership of pending changes.

## ADDED Requirements

### Requirement: Readiness

Collaboration implementation SHALL start only after core editing passes the hands-on checkpoint.

#### Scenario: Checkpoint missing

- **WHEN** the editor has a server connection without the required checkpoint
- **THEN** the project keeps concurrent editing disabled

### Requirement: Ordering and identity

The server SHALL order durable transactions once and refuse unsafe transformations.

#### Scenario: Target removed

- **WHEN** a participant commits an edit after another participant deletes its target
- **THEN** the server returns a conflict and preserves the pending text

### Requirement: Participant history

Undo SHALL preserve intervening edits from other participants.

#### Scenario: Same row

- **WHEN** two participants edit separate cells in a row and one requests undo
- **THEN** the other participant retains the accepted value

### Requirement: Recovery

Two real sessions SHALL converge after reconnect without duplicate accepted edits.

#### Scenario: Lost receipt

- **WHEN** a client resends a committed edit after reconnection
- **THEN** both participants observe one accepted edit and consistent results
