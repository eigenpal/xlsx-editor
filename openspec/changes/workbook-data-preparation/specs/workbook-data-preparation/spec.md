## Purpose

Users need repeatable imports and transformations with a clear source, preview and rollback.

## ADDED Requirements

### Requirement: Trusted input selection

The server SHALL execute only explicitly authorized plans over bounded snapshots.

#### Scenario: Stored query

- **WHEN** a workbook requests refresh on open
- **THEN** the editor preserves it and performs no external action

### Requirement: Bounded transformation

The server SHALL bound intermediate and output growth before publishing data.

#### Scenario: Many-to-many expansion

- **WHEN** a join exceeds its output limit
- **THEN** the worker stops and the destination remains untouched

### Requirement: Approval and replay

An accepted output SHALL match the authorized source versions and destination revision.

#### Scenario: Schema change

- **WHEN** a source changes after preview
- **THEN** the server requests a new preview before applying any output

#### Scenario: Recovery

- **WHEN** a worker fails after durable acceptance
- **THEN** the server restores the accepted output without contacting the source

### Requirement: Editable import output

Materialized cells SHALL remain editable. A repeat import SHALL require approval of every overwritten user change.

#### Scenario: Manual calculation after import

- **WHEN** a user accepts an import over a previously edited cell in manual mode
- **THEN** the preview identifies the overwritten value and acceptance records one history entry
- **AND** dependent calculations remain stale until requested
