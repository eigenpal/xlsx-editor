## Purpose

Users need to sort records, filter rows and edit tables without breaking references.

## ADDED Requirements

### Requirement: Whole records

Core SHALL sort complete records or refuse before modifying any cell.

#### Scenario: Protected data

- **WHEN** a sort would move a protected cell
- **THEN** the editor preserves the entire range and reports the restriction

#### Scenario: Header and total

- **WHEN** a user sorts table records
- **THEN** the header and total remain in place and the records retain their associated data

### Requirement: Independent visibility

Clearing a filter SHALL restore only rows that the filter hid.

#### Scenario: Manually hidden row

- **WHEN** a user clears a filter on an already hidden row
- **THEN** the row remains hidden

### Requirement: Dependent edits

A table edit SHALL preserve verified bindings and invalidate dependent calculations.

#### Scenario: Unknown binding

- **WHEN** a rename could change an unresolved reference
- **THEN** the editor refuses the rename and preserves all column identities

### Requirement: Validation

The editor SHALL enforce mandatory validation for the entire proposed edit.

#### Scenario: Paste failure

- **WHEN** one proposed value violates a mandatory rule
- **THEN** the editor rejects the batch without changing the workbook

### Requirement: Metadata movement

Core SHALL update affected notes, rules, filters, references and protected ranges together or refuse the entire operation.

#### Scenario: Move a note without review tools

- **WHEN** a user inserts a row above a supported worksheet note without any optional module
- **THEN** the note and its display anchor follow the original cell through save and reopen

#### Scenario: Protected boundary

- **WHEN** moving records would grant access to a protected region
- **THEN** the editor refuses before any record changes

### Requirement: Fresh keys and local checks

The editor SHALL reject stale sorting and filtering inputs and keep uncertain visibility states explicit.

#### Scenario: A stale sort key

- **WHEN** a user requests a sort by an unresolved formula
- **THEN** the records remain in place and the editor reports the calculation requirement

#### Scenario: Reopen a hidden row

- **WHEN** the editor cannot prove why a stored row is hidden after reopening
- **THEN** clearing a filter leaves that row hidden and explains the uncertainty

#### Scenario: Constant validation without a server

- **WHEN** a user violates a literal numeric rule with an enabled stop alert
- **THEN** core refuses the edit without invoking a formula evaluator
