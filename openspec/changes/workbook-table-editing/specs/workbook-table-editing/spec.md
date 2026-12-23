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

#### Scenario: A sort of a list with a worksheet filter

- **WHEN** a host sorts a list that has a worksheet filter without criteria and no table
- **THEN** core moves every record of the filter range with its format and hidden state, moves no other row, and writes no sort state

#### Scenario: A worksheet filter that a sort cannot keep true

- **WHEN** the worksheet filter has criteria or a stored sort state
- **THEN** core refuses the sort and changes nothing

#### Scenario: Content that uses the records by position

- **WHEN** a data consolidation, a linked control or shape, a query parameter, a scenario or a pivot table uses a record of a sort by its position
- **THEN** core refuses the sort of the table or of the worksheet filter, and changes nothing

#### Scenario: Hidden records of a worksheet filter

- **WHEN** a sort of a worksheet filter would change the order while a record is hidden or its row has a height of 0
- **THEN** core names those records on request, and moves them only after a confirmation

#### Scenario: A worksheet list in the editor

- **WHEN** a user opens the sort and filter dialog on a cell of a worksheet filter
- **THEN** the dialog shows the filter range and names a value directly below it, and it asks before a sort moves a record that does not show

#### Scenario: A sort that moves no record

- **WHEN** a user sorts records that already have the selected order
- **THEN** the dialog stays open, says that no record moved, and keeps the selected values

#### Scenario: A sort while a filter is active

- **WHEN** a user opens the sort and filter dialog on a table or a worksheet list with an active filter
- **THEN** the sort buttons are off and the dialog gives the reason before a press

#### Scenario: A record that the dialog cannot show

- **WHEN** a question of the dialog includes a record with a row height of 0
- **THEN** the dialog says that it cannot show that record, and gives a return as a way to see only the other records

#### Scenario: A record with no height in a table or a worksheet list

- **WHEN** a user opens the sort and filter dialog on a list that holds a record with a row height of 0
- **THEN** the dialog names the row of the record and says how to show it, also when the row is hidden too, and it never says that every record shows while the height is 0

#### Scenario: A filter that only a record with no height matches

- **WHEN** every record of the selected values is hidden for another reason or has a row height of 0
- **THEN** the dialog refuses the filter with the reason, and changes nothing

#### Scenario: The result of an action for a screen reader

- **WHEN** a sort or a filter completes and the dialog closes
- **THEN** the live region keeps the result of the action when the grid takes the focus, in each adapter

#### Scenario: A filter action after which every record shows

- **WHEN** a user applies, reapplies or clears a filter and every record of the table or the worksheet list shows
- **THEN** the live region says that all records show, with their number, or that the only record shows, and it never counts 0 records that do not show

#### Scenario: The header of a worksheet list

- **WHEN** a sort or a filter of a worksheet list completes and at least one record shows
- **THEN** the active cell is a cell that shows, and the action selects no header cell

### Requirement: Independent visibility

Clearing a filter SHALL restore only rows that the filter hid.

#### Scenario: Manually hidden row

- **WHEN** a user clears a filter on an already hidden row
- **THEN** the row remains hidden

#### Scenario: The state of the box for every value

- **WHEN** some values of a column are selected and others are not, on any page and also among the values that cannot change
- **THEN** the box for every value is partly selected, and a press selects every value, also the values that cannot change on their own

#### Scenario: Equal selections of values

- **WHEN** a user gives the values of a column the same selected states in different ways, also while the filter of another column leaves out some values
- **THEN** each apply gives the same result: no criterion when every value is selected, no change when the states match the stored criterion, and otherwise a criterion with exactly the selected values

#### Scenario: Filters of two columns

- **WHEN** a user selects some values of a column while the filter of another column leaves out every other value, applies them, and then clears the other filter
- **THEN** the selected values stay the filter of their column, also after a save, and only their records show

#### Scenario: Every value of a column

- **WHEN** a user presses the box for every value of a filtered column and applies
- **THEN** the filter of that column goes, the filters of the other columns stay, and the result says that another filter is still active

#### Scenario: Show records with no active filter

- **WHEN** a user shows the hidden records of a list that has no active filter
- **THEN** the question and the result say that the records show, and do not say that a filter is cleared

#### Scenario: A list with a worksheet filter

- **WHEN** a host filters a list that has a worksheet filter and no table, and then clears it
- **THEN** core changes the filter of the file, shows only the rows that the filter hid in the session, and keeps the rows hidden in the file

#### Scenario: A table on the rows of a worksheet filter

- **WHEN** a worksheet filter would hide the rows of a table beside its range
- **THEN** core refuses the filter and changes nothing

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

#### Scenario: Show rows whose reason is not known

- **WHEN** a user confirms, after the editor names the hidden rows, that every hidden record shows
- **THEN** one undo step shows all hidden records of the table and clears its filters, and the editor never selects only some of them

#### Scenario: Constant validation without a server

- **WHEN** a user violates a literal numeric rule with an enabled stop alert
- **THEN** core refuses the edit without invoking a formula evaluator
