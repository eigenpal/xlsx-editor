## MODIFIED Requirements

### Requirement: Sheet protection

On protected sheets, the store SHALL refuse locked values and forbidden format, size or structural edits with `locked`. It SHALL refuse formats changing `@locked` or `@hidden` and preserve both on format clear. Cells default to locked unless their format or style unlocks them. The editor SHALL preserve `x:sheetProtection` (`CT_SheetProtection`, ECMA-376 Part 1, 18.3.1.85) except through authorized protection commands. It SHALL refuse unsupported settings or credentials.

#### Scenario: Explicit management

- **WHEN** an authorized user sets supported sheet protection on an unprotected sheet
- **THEN** a subsequent edit of a locked cell fails in the grid and through automation
- **AND** the same protection applies after save and reopen

#### Scenario: Unknown protection method

- **WHEN** a user requests removal of protection with an unsupported verification method
- **THEN** the store refuses and preserves the protection, workbook revision and history

#### Scenario: A locked cell

- **WHEN** a sheet is protected and a user types a value into a cell whose cell format states no protection
- **THEN** no cell editor opens, the command returns the refusal `locked`, the reason is announced once, and the workbook and the undo history do not change

#### Scenario: An unlocked cell

- **WHEN** a sheet is protected and a user enters a value into a cell whose cell format sets `x:protection/@locked` to false
- **THEN** the store applies the edit as on a sheet that is not protected

#### Scenario: A cell with only a row or column format

- **WHEN** a sheet is protected and a value is entered into a cell that does not exist, in a column whose `x:col/@style` names an unlocked cell format
- **THEN** the store applies the edit, and the new cell takes the column format

#### Scenario: The cell style fallback

- **WHEN** a cell format has no `x:protection` and no `@applyProtection`, and its cell style sets `x:protection/@locked` to false
- **THEN** a cell with that format is unlocked, and a cell format with `@applyProtection` set to true and no `x:protection` is locked

#### Scenario: Format cells

- **WHEN** a sheet is protected and a user applies or clears a format
- **THEN** the store refuses it with `locked` unless `@formatCells` is false, and the toolbar disables the format and clear-format controls with the reason that formatting cells is not allowed
- **AND** when `@formatCells` is false, a new cell format that changes the `@locked` or `@hidden` protection of a cell is still refused with `locked` and the lock `cell`

#### Scenario: A clear of formats keeps the protection

- **WHEN** a sheet is protected with `formatCells="0"`, and a clear of formats meets an unlocked cell whose format is not format 0
- **THEN** the cell gets format 0 with its own protection, in a record that the clear appends when no record holds it, and the cell stays unlocked

#### Scenario: Structural attributes

- **WHEN** a sheet is protected and a user inserts or deletes rows or columns
- **THEN** the store refuses each of the four commands with `locked` unless its attribute (`@insertRows`, `@deleteRows`, `@insertColumns`, or `@deleteColumns`) is false, and an allowed deletion deletes locked cells too

#### Scenario: The hash is kept and never checked

- **WHEN** a protected sheet with a password hash is edited where the protection allows it, and saved
- **THEN** the saved `x:sheetProtection` keeps its hash, salt, and spin count as the file held them, and the editor reads none of them

#### Scenario: The locked code

- **WHEN** the store refuses an op for the protection of its sheet or its workbook
- **THEN** the refusal has the code `locked`, its message is in the shared strings, and a toolbar control that it locks shows a disabled reason by the same protection rule
- **AND** the refusal has `lock` set to the rule that refused it: `cell` for a locked cell that a value edit or a clear of values changes, for a cut of a locked cell that holds content, or for a new cell format that changes the protection of a cell; `format` when the sheet does not allow formatting cells (a format, a clear of formats, or the formats part of a clear of values and formats); `structure` for an insert or a delete that the sheet does not allow; `size` for a column width or a row height that the sheet does not allow (`@formatColumns`, `@formatRows`); or `workbook` for a sheet op when `x:workbookProtection/@lockStructure` is true
- **AND** a refusal of a format, a clear, a structure edit, a cut, or a paste has `command` set to that command: `format`, `clear`, `clearAll`, `structure`, `cut`, or `paste`; the message names the rule and the command, so a clear of formats on unlocked cells never says that a cell is locked
- **AND** a refusal of a value edit, a resize, or a sheet op has no `command`; its rule (`cell`, `size`, or `workbook`) names the message
