## Purpose

Offer optional workbook features without changing the safety or availability of basic editing.

## ADDED Requirements

### Requirement: Everyday operations in core

Core SHALL support preview, local editing, basic tables, sorting, filtering, undo and save without any optional module. Core SHALL identify stale results and refuse operations that depend on unverified data.

#### Scenario: An offline register

- **WHEN** a user opens a register with stored charts and reports in a standalone editor
- **THEN** the user can preview supported objects, edit a quantity, filter a literal key and save locally
- **AND** the editor preserves unavailable objects without uploading the workbook or evaluating formulas

### Requirement: Licensed capabilities

The project SHALL place advanced authoring and professional workflows in optional modules under the EigenPal Pro License. The separate server package SHALL use the EigenPal Pro License and own worksheet calculation and expensive jobs.

#### Scenario: A large report

- **WHEN** an authorized host enables report editing and requests an aggregation above the local work limit
- **THEN** the server performs the aggregation within its resource limits
- **AND** the client receives bounded results for display

#### Scenario: No server

- **WHEN** an edit requires calculation and the host has no server
- **THEN** the editor identifies stale values and unavailable actions
- **AND** no browser worker evaluates the worksheet

### Requirement: Independent modules

The host SHALL select optional capabilities explicitly. All modules SHALL use the same core instance. The browser SHALL exclude server calculation code.

#### Scenario: Only diagram editing is installed

- **WHEN** a host imports only the diagrams entry with core
- **THEN** it can edit supported charts without loading pivot authoring or collaboration
- **AND** unavailable report actions cannot modify the file

### Requirement: Safe degradation

An unavailable module SHALL leave stored content intact and SHALL refuse any edit it cannot validate.

#### Scenario: A handler disappears

- **WHEN** a connected host loses its report handler during an edit
- **THEN** the client preserves pending input and the original report remains intact

### Requirement: Coherent publication

Connected consumers SHALL show verified data from compatible source versions or indicate stale or unavailable results.

#### Scenario: Stale report in a dashboard

- **WHEN** source calculations complete while manual report refresh remains pending
- **THEN** dependent charts and dashboard totals remain visibly stale
- **AND** the user can still inspect independent current cells

### Requirement: Work checks for every capability

Each capability SHALL include a reproducible work check when it adds an action, reader, cache, job or subscription. The check SHALL verify the result, identify callers and owners, count work and test resource release. An integration check SHALL verify shared work without hiding the costs of each consumer.

#### Scenario: Another consumer uses the same source

- **WHEN** a module adds a second visible reader of a reusable result
- **THEN** the check identifies both requests and counts the shared computation once
- **AND** it detects an injected duplicate computation, even when both answers are correct

#### Scenario: An inactive reader remains subscribed

- **WHEN** a hidden panel keeps requesting data after its last visible consumer closes
- **THEN** the check identifies the remaining caller and fails on the unexpected work
- **AND** the same check verifies that an independent visible reader still gets the correct result
