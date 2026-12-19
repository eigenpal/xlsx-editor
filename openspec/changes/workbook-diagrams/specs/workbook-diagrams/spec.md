## Purpose

Preview stored drawings safely and edit charts and diagrams without losing their bindings.

## ADDED Requirements

### Requirement: Independent preview

Core SHALL preview supported stored objects without the optional editor or server. It SHALL preserve unsupported objects and identify missing previews.

#### Scenario: An unavailable source

- **WHEN** a chart has stored points and an external source
- **THEN** the preview uses the stored points and sends no external request

#### Scenario: Unsupported diagram

- **WHEN** a diagram has neither supported layout nor usable fallback
- **THEN** the client identifies it and a save preserves its original parts

### Requirement: Optional authoring

The diagrams module SHALL provide full reading, creation, writing and editing through typed transactions. It SHALL preserve unrelated content and refuse unsafe changes before mutation.

#### Scenario: Two owners

- **WHEN** two frames share a part and the user edits one
- **THEN** only the selected object changes
- **AND** undo and redo preserve both objects and all required links

#### Scenario: Unsupported transformation

- **WHEN** a sheet edit could invalidate an unreadable chart reference
- **THEN** the store refuses the transaction and leaves the original package intact

### Requirement: Connected data

The diagrams module SHALL consume verified results from one generation and SHALL NOT calculate worksheet formulas.

#### Scenario: A late result

- **WHEN** a chart source changes twice and the earlier result arrives last
- **THEN** the chart keeps the later generation and the saved cache matches that generation

#### Scenario: Missing server capability

- **WHEN** an authoring action needs a handler that the connected host lacks
- **THEN** the editor refuses the action and reports the missing capability

### Requirement: Preview freshness and confidentiality

The client SHALL distinguish stored, stale and verified series. The server SHALL check source permissions before delivering chart data.

#### Scenario: Standalone source change

- **WHEN** a user edits a source and reopens a saved chart without recalculation
- **THEN** the client identifies its cached series as unverified and never mixes generations

#### Scenario: Restricted series

- **WHEN** a viewer cannot read the underlying data
- **THEN** the response excludes the restricted cache, fallback image and data labels

#### Scenario: Diagram node edit

- **WHEN** an edit would leave an outdated fallback
- **THEN** the module updates or safely removes the fallback atomically or refuses the edit
