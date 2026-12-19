## Purpose

Reconcile authorized records without losing differences, double counting amounts or changing approved evidence.

## ADDED Requirements

### Requirement: Independent controls

The server SHALL retain source identities, control totals, exclusions and the approved currency and rounding policy. It SHALL expose unresolved amounts even when grand totals agree.

#### Scenario: An offsetting error

- **WHEN** two entries cancel in the total but belong to different accounts
- **THEN** the account controls retain both exceptions

#### Scenario: Missing exchange rate

- **WHEN** a comparison needs a conversion with no authorized rate
- **THEN** the comparison reports the missing input without guessing a rate

### Requirement: Allocation integrity

The server SHALL prevent duplicate or excessive allocations and distinguish incomplete searches from unique matches.

#### Scenario: Ambiguous candidates

- **WHEN** two eligible receipts have identical amounts and no distinguishing reference
- **THEN** neither receipt receives an automatic allocation

#### Scenario: Concurrent decisions

- **WHEN** two approvals would consume the same remaining amount
- **THEN** only one succeeds and the server refuses the other in full with the current remainder

### Requirement: Period evidence

The host SHALL retain approved evidence separately from editable cells and require renewed review after any relevant change.

#### Scenario: Revised statement

- **WHEN** a corrected statement replaces a previously approved input
- **THEN** the prior approval remains attached to its original version and the new comparison awaits review
- **AND** the prior workbook projection shows a stale state
