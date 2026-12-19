## Purpose

Preserve saved pivot tables and update authorized reports without exposing unrelated source data.

## ADDED Requirements

### Requirement: Stored preview

Core SHALL preserve report parts and preview available output cells without evaluating formulas or refreshing sources.

#### Scenario: Missing cache records

- **WHEN** a worksheet includes saved output but its cache omits records
- **THEN** the editor displays the stored cells without fetching data or claiming a current result

### Requirement: Optional report authoring

The pivots module SHALL plan typed report edits and preserve shared owners, filters and unknown content.

#### Scenario: Delete a shared report

- **WHEN** the user removes one of two reports sharing a cache
- **THEN** the other report keeps its definition, cache, source and relationships

### Requirement: Atomic refresh

The server SHALL invalidate affected reports after source edits and publish verified results by source revision. It SHALL refuse collisions and oversized output before changing any report.

#### Scenario: Shared cache

- **WHEN** two reports share a source and one has a local filter
- **THEN** one refresh updates both reports while preserving the local filter
- **AND** readers and charts use the same result generation

#### Scenario: Occupied destination

- **WHEN** the new report would overwrite unrelated cells
- **THEN** the server preserves those cells and the prior reports and identifies the collision

#### Scenario: Worker failure

- **WHEN** a worker stops while aggregating a large source
- **THEN** recovery restores the accepted edits and leaves the previous report visibly stale

### Requirement: Restricted source access

The server SHALL authorize each source, report, detail request and download separately.

#### Scenario: Aggregate access only

- **WHEN** a report viewer lacks permission for individual source records
- **THEN** the viewer receives only permitted totals and cannot retrieve detail rows or the embedded cache

### Requirement: Refresh ownership

A refresh SHALL update derived results without adding an undo entry. It SHALL preserve cache storage preferences and stale status.

#### Scenario: A report grows into a spill

- **WHEN** the proposed output overlaps a spill
- **THEN** the server identifies the occupied address and retains the prior report and spill

#### Scenario: Source change without refresh

- **WHEN** the server saves a changed source before report refresh
- **THEN** it records the cache as invalid and honors the setting that excludes stored records

#### Scenario: Missing report capability

- **WHEN** the connected host lacks the matching report handler
- **THEN** it refuses the request and preserves all report parts

#### Scenario: Standalone source edit

- **WHEN** a user edits a report source without the optional report editor and reopens the saved workbook
- **THEN** core identifies the invalid cache, stale output cells and affected chart previews

#### Scenario: Rename without chart authoring

- **WHEN** a report with a verified chart binding changes name without the diagrams editor
- **THEN** the report operation updates the source name atomically and preserves all other chart content
