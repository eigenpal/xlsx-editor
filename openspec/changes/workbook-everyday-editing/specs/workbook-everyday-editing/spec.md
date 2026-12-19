## Purpose

Keep everyday work possible in standalone core. Preserve the last recoverable workbook after a failure.

## ADDED Requirements

### Requirement: Safe file lifecycle

Core SHALL preserve the source on failed save, conflict, unsupported conversion or template reuse.

#### Scenario: An approved template

- **WHEN** a user creates a project from a protected template
- **THEN** a separate workbook receives only the designated input resets
- **AND** the original bytes, formulas, names and protection remain intact

#### Scenario: A concurrent destination change

- **WHEN** another writer changes the destination during a save
- **THEN** the save reports a conflict and retains the draft and last accepted edits

### Requirement: Sparse accessible views

Core SHALL support keyboard navigation and visible work proportional to the viewport.

#### Scenario: Entire column with a frozen heading

- **WHEN** a keyboard user selects a complete column and changes zoom
- **THEN** the heading stays aligned and the active address remains available to assistive technology
- **AND** the selection creates no cells or undo entries

### Requirement: Formula entry without evaluation

Core SHALL keep an uncommitted draft separate and invalidate unproven results when committing translated formulas.

#### Scenario: Mixed references

- **WHEN** a user fills `=$A2*B$1` from C2 to D4
- **THEN** D4 holds `=$A4*C$1` without a copied result
- **AND** the browser performs no evaluation

### Requirement: Atomic bulk edits

Core SHALL validate the complete target plan and commit each approved batch as one undoable edit.

#### Scenario: Visible destinations

- **WHEN** a user pastes twelve values into twelve visible records of a filtered 1,000-row register
- **THEN** only those twelve records change in visible order
- **AND** one undo restores all twelve and their selection

#### Scenario: A changed destination

- **WHEN** a filter or protection change invalidates a prepared replacement
- **THEN** the editor changes no cell and explains which condition changed

### Requirement: Typed input and safe export

The editor SHALL keep untrusted imported text literal and escape formula-like fields on delimited export.

#### Scenario: Delimited identifiers and descriptions

- **WHEN** a user imports and exports `000123`, `123` and a description beginning with `=`
- **THEN** both identifiers remain distinct and the decoded description cannot start a formula

### Requirement: Preserved display and print settings

Core SHALL retain unrelated style data and use the same print geometry for preview and paginated output.

#### Scenario: Repeating headings

- **WHEN** a user changes a number format on a sheet with two print pages and repeating headings
- **THEN** the saved numeric value stays unchanged and both pages retain their headings after reopen
