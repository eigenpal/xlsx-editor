## Purpose

Use authorized versioned inputs and deliver only the data that a recipient can read.

## ADDED Requirements

### Requirement: Explicit sources

The host SHALL supply versioned data separately from stored relationships and refresh preferences.

#### Scenario: An external source is unavailable

- **WHEN** a user opens a workbook with an external connection and no authorized snapshot
- **THEN** the editor preserves its parts, indicates unavailable data and makes no external request

#### Scenario: A version changes

- **WHEN** source A changes during a run with independent source B
- **THEN** consumers reject obsolete results for A and preserve verified results for B

### Requirement: Equivalent automation

Automation SHALL honor the same authorization, typed operation, history and calculation contracts as interactive editing.

#### Scenario: A retry after a lost response

- **WHEN** an authorized host retries an accepted batch with the same identity and content
- **THEN** it receives the original receipt without another edit or event

### Requirement: Consistent output

Paginated output SHALL use the preview geometry and one authorized source revision.

#### Scenario: A change during rendering

- **WHEN** an input changes after rendering the first page
- **THEN** the job completes from its authorized pinned state or discards the entire staged output
- **AND** the output never mixes revisions

### Requirement: Restricted delivery

The host SHALL refuse a full download without complete read access. It SHALL verify each separate projection before delivery.

#### Scenario: A hidden source

- **WHEN** a recipient may see a summary but lacks permission to read underlying records
- **THEN** the recipient cannot download the original workbook or inspect restricted values through caches or descriptions
- **AND** exporting an authorized summary leaves the source unchanged

#### Scenario: Permission expires

- **WHEN** permission expires after staging and before delivery
- **THEN** the host releases no bytes and discards the staged delivery
