## Purpose

Trace estimates and forecasts to approved quantities, rates and changes while protecting original baselines.

## ADDED Requirements

### Requirement: Comparable inputs

The workflow SHALL retain source identity, dimensions, rate versions and explicit pricing assumptions.

#### Scenario: Incompatible units

- **WHEN** a line measures area but its only rate prices volume
- **THEN** the estimate identifies the missing conversion input and leaves the line unresolved

#### Scenario: Incomplete bid

- **WHEN** a supplier excludes a required item
- **THEN** the comparison shows the scope difference without inserting a zero price

### Requirement: Immutable baseline

A proposal SHALL affect only its scenario until approval. Each approval SHALL update the current budget at most once.

#### Scenario: Partial approval

- **WHEN** a reviewer accepts the quantity increase but leaves a proposed rate unapproved
- **THEN** the baseline stays unchanged and the budget includes only the approved quantity difference
- **AND** replaying the same approval leaves the current budget at 2,200 in the worked case

### Requirement: Cost and progress integrity

The server SHALL distinguish posted amounts from open commitments and previous claims from current progress.

#### Scenario: Partial invoice

- **WHEN** a posted invoice consumes part of a commitment
- **THEN** the forecast includes the posted amount and only the unconsumed balance of that commitment

#### Scenario: Duplicate claim

- **WHEN** a user resubmits an approved claim
- **THEN** the prior receipt remains valid and cumulative certified quantities do not increase

### Requirement: Restricted reporting

A summary export SHALL include only approved data that the recipient can access.

#### Scenario: Confidential unit rates

- **WHEN** a reviewer requests a summary without access to the rate library
- **THEN** the export excludes confidential rates, source worksheets, formula references and caches that expose those rates

### Requirement: Visible overruns and releases

The host SHALL preserve differences in excess of authorized commitments and apply each release at most once.

#### Scenario: Invoice exceeds the open amount

- **WHEN** a request for 700 reaches an open commitment of 600
- **THEN** the reviewer sees the full request and a 100 overrun without an automatic allocation

#### Scenario: Release retry

- **WHEN** a reviewer retries the same release of 20 against an original hold of 50
- **THEN** the held balance remains 30
