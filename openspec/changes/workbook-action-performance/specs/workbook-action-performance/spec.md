## Purpose

Detect unnecessary workbook work while preserving correct results and bounded memory.

## ADDED Requirements

### Requirement: Action coverage

The development checks SHALL discover action routes independently from test cases and verify outcomes before accepting work counts.

#### Scenario: An untested route appears

- **WHEN** a new shortcut invokes a command already tested through a menu
- **THEN** the coverage check identifies the missing shortcut case

### Requirement: Bounded reads

The checks SHALL count visits, builds and copies by owner and caller across synchronous and deferred work.

#### Scenario: Unrelated rows grow

- **WHEN** the number of unrelated rows increases with the same selection and viewport
- **THEN** a warm selection move performs no worksheet index build or formula evaluation

#### Scenario: A hidden control

- **WHEN** a user closes a pane and moves the selection
- **THEN** the former pane requests no further data

### Requirement: Verified reuse

Each owner SHALL bound retained state and recompute when it cannot prove validity. The checks SHALL compare incremental and clean results, including refusals.

#### Scenario: A missed revision

- **WHEN** a consumer misses a structural change
- **THEN** it discards unproven results and reports the reason for rebuilding

#### Scenario: A late response

- **WHEN** a cancelled request finishes during the next action
- **THEN** the check attributes its work to the original action and verifies no obsolete update becomes visible

### Requirement: Incremental scalar commits

A stable scalar replacement SHALL avoid a full worksheet index rebuild and retain the same validation outcome as a fresh read.

#### Scenario: Existing cell

- **WHEN** a user replaces a number in an existing nonwrapped row without structural changes
- **THEN** the updated index equals a fresh index after reopen, including ordered problem entries
- **AND** the edit does not rebuild the full index or visit every unchanged row height

#### Scenario: Restore a row

- **WHEN** a user undoes and redoes a replacement
- **THEN** each restored index and visible geometry equals a fresh read of that state

### Requirement: History retention

The editor SHALL bound history by retained bytes and entry count while preserving its advertised undo behavior.

#### Scenario: Large inverse operations

- **WHEN** a large paste would exceed the available history reservation
- **THEN** the editor either retains a complete recoverable entry within budget or refuses before mutation

### Requirement: Traceable work from the first implementation

Each new action, consumer, cache and job SHALL include a reproducible work check with its first implementation. A diagnostic report SHALL identify the initiating action, actual caller, work owner, units, outcome and remaining work. The check SHALL verify the result independently before accepting a measurement.

#### Scenario: Another consumer uses an existing read

- **WHEN** a new panel requests an existing query through a local selector
- **THEN** the coverage check reports the new caller until a test exercises it
- **AND** tests verify its active, inactive, reopened and disposed states

#### Scenario: A probe misses a fault

- **WHEN** a test injects an extra traversal and the probe reports no change
- **THEN** the developer check fails and rejects the measurement

### Requirement: Cache decisions and traversal costs

A cache owner SHALL report why it retained, rebuilt, evicted or bypassed a result. The recorder SHALL count physical builds separately from consumer requests, list visits, copies and retained bytes.

#### Scenario: Two callers share an answer

- **WHEN** two callers request the same valid input and mode during one build
- **THEN** the report attributes both requests and counts the shared build once
- **AND** independent walks over the shared result each contribute their full visit count

#### Scenario: Resume after a change

- **WHEN** an edit invalidates a partially traversed range
- **THEN** a subsequent read discards the obsolete cursor and agrees with a clean traversal
- **AND** the report identifies the invalidating edit and subsequent rebuilding caller

### Requirement: Calibrated browser cache limits

A cache owner SHALL limit entries and charged bytes. Diagnostic checks SHALL distinguish estimates from observed memory. They SHALL calibrate the charges against matched generated runs and check disposal independently.

#### Scenario: An uncharged buffer

- **WHEN** a cache retains an uncharged buffer that exceeds the fixed measurement allowance
- **THEN** the calibration check fails even if the reported charge stays within budget

#### Scenario: Two readers retain the same entry

- **WHEN** one reader closes and another still needs the same entry
- **THEN** the owner counts the shared storage once and keeps the remaining answer valid
- **AND** disposal releases the charge when no owner retains the entry

### Requirement: Visible response and input overlap

The browser checks SHALL measure each input through its first correct frame and verify the next input independently. Deferred work SHALL keep its original cause even when a later action uses the same revision.

#### Scenario: Delayed next key

- **WHEN** a first key displays promptly but pending work blocks the next key
- **THEN** the second measurement includes its queue delay and reports the breach on a controlled run

#### Scenario: Correct model and incorrect display

- **WHEN** the stored draft is correct but the caret is hidden or the previous suffix remains visible
- **THEN** the check rejects the frame and cannot report a successful response

### Requirement: Comparable and bounded evidence

Reports SHALL distinguish unknown measurements from zero work. Checks SHALL reject incomplete evidence and unsafe diagnostic fields. Detailed instrumentation SHALL stay outside ordinary builds.

#### Scenario: A contradictory measurement

- **WHEN** recorded hits and misses exceed the number of requests for the same read and scope
- **THEN** the check rejects the report even if the measured work stays below the limit

#### Scenario: A watched file changes during a run

- **WHEN** a source file changes while an earlier check runs
- **THEN** the watcher identifies the superseded run and checks the new inputs before reporting success

#### Scenario: A base lacks a counter

- **WHEN** the base revision does not report a required counter
- **THEN** its comparison is unavailable and the current absolute limit still applies

#### Scenario: A recording fills its buffer

- **WHEN** a recording exceeds its byte or event limit
- **THEN** it reports loss and cannot pass as complete
- **AND** ordinary work and cleanup continue within their own limits
