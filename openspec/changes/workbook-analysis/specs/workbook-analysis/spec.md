## Purpose

Users need to explore alternatives and explain results without changing the live workbook during a trial.

## ADDED Requirements

### Requirement: Isolated alternatives

Trials SHALL leave the live workbook and history unchanged until the user accepts a verified candidate.

#### Scenario: Changed input

- **WHEN** another edit changes the base revision during a trial
- **THEN** the server refuses to apply the obsolete candidate

### Requirement: Bounded search

The server SHALL report termination reasons and verify residuals and constraints independently.

#### Scenario: Time limit

- **WHEN** a search stops before proving optimality
- **THEN** the server labels the best permitted candidate without claiming an optimum

### Requirement: Safe diagnostics

Auditing SHALL follow the selected result and honor all read permissions.

#### Scenario: Skipped branch

- **WHEN** a user inspects a conditional expression with an unused branch
- **THEN** the explanation identifies the unused branch without executing it

#### Scenario: Restricted input

- **WHEN** a trace reaches a protected source
- **THEN** the response omits unauthorized addresses and values
