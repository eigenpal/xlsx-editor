## ADDED Requirements

### Requirement: Sheet names

The store SHALL refuse a sheet name that is empty, longer than 31 UTF-16 code units, holds one of `[ ] : * ? / \`, a control character, another character that XML 1.0 cannot hold, or an `ST_Xstring` escape sequence (`_xHHHH_`), starts or ends with an apostrophe, or matches another sheet name without case, also after both names take their canonical composition (NFC).

#### Scenario: A name that is taken

- **WHEN** the user renames a sheet to the name of another sheet in other case
- **THEN** the store refuses the edit with `sheet-name-taken`

#### Scenario: A name with a colon

- **WHEN** the user renames a sheet to `A:B`
- **THEN** the store refuses the edit with `sheet-name-invalid`

#### Scenario: A name with an escape sequence

- **WHEN** the user renames a sheet to `_x0041_`
- **THEN** the store refuses the edit with `sheet-name-invalid`

#### Scenario: Canonically equal names

- **WHEN** the workbook has the sheet `Café`, with U+00E9, and the user adds a sheet `Café`, with `e` and U+0301
- **THEN** the store refuses the edit with `sheet-name-taken`

#### Scenario: Names that differ only by a character with a longer uppercase

- **WHEN** the workbook has the sheets `Maße` and `MASSE`, and the user renames `Maße`
- **THEN** only `Maße` and the references to it change

#### Scenario: Two sheets of a file with the same name without case

- **WHEN** a file has the sheets `Data` and `DATA`, a formula holds `=DATA!A1`, and the user renames or deletes one of them
- **THEN** the store refuses the edit with `sheet-name-ambiguous`, with the other sheet as the subject

#### Scenario: A rename of a sheet name that no reference names

- **WHEN** a file has the sheets `Data` and `DATA`, no reference names either of them, and the user renames `Data` to `X`
- **THEN** the sheet gets the new name, and a later edit of `DATA` is not refused for the name

#### Scenario: A sheet name of another workbook

- **WHEN** `Sum!A1` holds `=SUM([1]Jan:Mar!A1)`, and the user renames the local sheet `Jan`
- **THEN** the sheet gets the new name, and `Sum!A1` keeps its text

### Requirement: Add a sheet

The store SHALL add a worksheet with a new part, relationship, content type override, and `sheetId`, at the requested position. It SHALL refuse an add with `structure-blocked`, with the `about` kind `macros`, when the workbook holds macros.

#### Scenario: Add and save

- **WHEN** the user adds a sheet and saves
- **THEN** the saved workbook has the new sheet at that position, and it opens with no repair prompt

#### Scenario: A formula that already names the new name

- **WHEN** `Sheet1!A1` holds `=Data!A1` with a cached error, and the user adds a sheet named `Data`
- **THEN** the saved workbook asks for a full calculation on load, so the cached result is not shown as current

#### Scenario: A function that reads sheet names or positions

- **WHEN** a cell formula or a defined name calls `INDIRECT`, `CELL`, `INFO`, `_xlfn.SHEET`, `_xlfn.SHEETS`, or `_xlfn.FORMULATEXT`, or a defined name calls a macro function `GET.*`, such as `GET.WORKBOOK` or `GET.DOCUMENT`, and the user adds, renames, or moves a sheet
- **THEN** the cached results are marked stale, and the saved workbook asks for a full calculation on load

### Requirement: Rename a sheet

The store SHALL rewrite every reference to a renamed sheet in formulas, defined names, internal hyperlink locations, and hyperlink relationship targets that are a fragment (`#Data!A1`). It SHALL refuse the rename of a sheet of the opened file when the workbook holds a chart, a pivot table, a sheet that is not a worksheet, or a relationship outside the allowlist of design D4 of the first change. It SHALL also refuse the rename when other content that it does not rewrite names the sheet.

#### Scenario: A formula on another sheet

- **WHEN** `Sheet2!A1` holds `=Sheet1!B2` and the user renames `Sheet1` to `Data 1`
- **THEN** `Sheet2!A1` holds `='Data 1'!B2`

#### Scenario: A formula that already names the new name of a rename

- **WHEN** `Sheet1!A1` holds `=Data!A1` with a cached error, and the user renames `Sheet2` to `Data`
- **THEN** the saved workbook asks for a full calculation on load, so the cached result is not shown as current

#### Scenario: A chart in the workbook

- **WHEN** the workbook holds a chart that does not name the sheet, and the user renames the sheet
- **THEN** the store refuses the edit with `structure-blocked`, with the chart part as the subject

#### Scenario: The sheet menu in a workbook with a chart

- **WHEN** the workbook holds a chart, a pivot table, a sheet that is not a worksheet, or a workbook or package relationship outside the allowlist, and the user opens the menu of a sheet tab
- **THEN** Rename and Delete of each sheet of the opened file are disabled with the reason `sheetEditBlocked`, which names the part. F2 or a double-click starts no rename. Each such tab shows that reason in its title and its accessible description

#### Scenario: The sheet tabs in a workbook that holds macros

- **WHEN** the workbook has a macro project relationship or a macro sheet, and the user opens the menu of a sheet tab
- **THEN** Rename and Delete are disabled with the reason `sheetEditBlocked`, which names the macros, and the add button, Move left, and Move right are disabled with the reason `sheetOrderBlocked`, because macro code can read a sheet by its position. The store refuses the same edits with `structure-blocked`

#### Scenario: The tab of a chartsheet

- **WHEN** the workbook holds a chartsheet
- **THEN** its tab is disabled, opens no menu, and shows the reason `notWorksheet` in its title and its accessible description: "This sheet is not a worksheet, or its part is missing. The editor cannot show, rename, delete, or move it."

#### Scenario: A drawing that names the sheet

- **WHEN** a shape on another sheet has a `textlink` to `Sheet1!$A$1`, and the user renames `Sheet1`
- **THEN** the store refuses the edit with `structure-blocked`, with the drawing part as the subject

### Requirement: Rename or delete a sheet that the session added

In a workbook whose content refuses a rename and a delete of the sheets of the opened file, the store SHALL apply a rename or a delete of a sheet that an add op of the session made, subject to the other rules of the op. It SHALL refuse it when that content can refer to the sheet: its text names the sheet, it relates to the sheet part, or it is not text.

#### Scenario: A sheet added to a workbook with a chart

- **WHEN** the workbook holds a chart that does not name `Sheet3`, and the user adds `Sheet3` and then renames or deletes it
- **THEN** the store applies the edit, and the sheet menu enables Rename and Delete of `Sheet3`. After a save and a reopen, `Sheet3` is a sheet of the file, and the store refuses its rename

#### Scenario: A chart that names the added sheet

- **WHEN** a chart formula names `Sheet3!$A$1` and no sheet has that name, and the user adds `Sheet3`
- **THEN** the store refuses a rename and a delete of `Sheet3` with `structure-blocked`, with the chart part as the subject, and the sheet menu disables them with `sheetEditBlocked`

### Requirement: Delete a sheet

The store SHALL remove a deleted sheet with its part, relationships, and override, turn each reference to it, with its address, into `#REF!` (a hyperlink whose relationship target names it takes `#REF!` as its location), remove its sheet-scoped defined names, and SHALL refuse to delete the last visible sheet.

#### Scenario: A reference to the deleted sheet

- **WHEN** `Sheet2!A1` holds `=Sheet1!B2` and the user deletes `Sheet1`
- **THEN** `Sheet2!A1` holds `=#REF!`

#### Scenario: A range operand

- **WHEN** `Sheet2!A1` holds `=Sheet1!A1:Sheet1!B2` and the user deletes `Sheet1`
- **THEN** `Sheet2!A1` holds `=#REF!`

#### Scenario: A stored sheet name longer than 31 characters

- **WHEN** a file stores a sheet name of 40 characters, and the user deletes or moves another sheet, or inserts a row
- **THEN** the store refuses the edit with `sheet-name-too-long`, with the full stored name as the subject, and a rename of that sheet to a shorter name is applied

#### Scenario: A custom workbook view of the sheet

- **WHEN** a custom workbook view has the `sheetId` of the sheet as `@activeSheetId`, and the user deletes the sheet
- **THEN** the store refuses the edit with `structure-blocked`

#### Scenario: Undo a delete in a workbook with a calculation chain

- **WHEN** the workbook has formulas and a calculation chain, and the user deletes a sheet, undoes, and saves
- **THEN** the saved workbook has no relationship or content type override to the dropped chain

#### Scenario: The last visible sheet

- **WHEN** the user deletes the only visible sheet
- **THEN** the store refuses the edit with `last-sheet`

### Requirement: Move a sheet

The store SHALL move a sheet to a new position and keep `@localSheetId` and the active tab on their sheets. It SHALL refuse with `sheet-range-blocked` a move that changes the sheets between the ends of a 3-D reference or which end comes first in tab order, and a delete of the start or end sheet of one. The editor SHALL refuse a move of a sheet that is not a worksheet with `structure-blocked`, with the sheet name as the subject.

#### Scenario: A move in a workbook that holds macros

- **WHEN** the workbook holds a macro project or a macro sheet, and the user moves a sheet
- **THEN** the store refuses the move with `structure-blocked` and the `about` kind `macros`, because macro code can read a sheet by its position

#### Scenario: A sheet-scoped name

- **WHEN** a defined name is scoped to the second sheet and the user moves that sheet to the front
- **THEN** the name has `@localSheetId` 0

#### Scenario: A workbook with no view

- **WHEN** the workbook has no `x:bookViews`, so its active tab is the first sheet, and the user moves the first sheet to the end
- **THEN** the workbook has one `x:workbookView` with `@activeTab` 2 and no `@firstSheet`

#### Scenario: A move outside a 3-D reference

- **WHEN** `Sum!A1` holds `=SUM(Jan:Mar!A1)` and the user moves the sheet `Notes`, which is not between `Jan` and `Mar`, to the front
- **THEN** the sheet moves, and `Sum!A1` keeps its text

#### Scenario: A move into a 3-D reference

- **WHEN** `Sum!A1` holds `=SUM(Jan:Mar!A1)` and the user moves `Notes` between `Jan` and `Feb`
- **THEN** the store refuses the edit with `sheet-range-blocked`, with `Sum!A1` as the subject

#### Scenario: A swap of the ends of a 3-D reference

- **WHEN** `Sum!A1` holds `=SUM(Jan:Feb!A1)` and the user moves `Feb` before `Jan`
- **THEN** the store refuses the edit with `sheet-range-blocked`, with `Sum!A1` as the subject

#### Scenario: A move of a chartsheet

- **WHEN** the sheets are the worksheets `A` and `B` and the chartsheet `Chart1`, and a host calls `moveSheet` for `Chart1`
- **THEN** the editor refuses the edit with `structure-blocked`, with `Chart1` as the subject, and a move of `A` past `Chart1` applies

#### Scenario: A delete inside a 3-D reference

- **WHEN** `Sum!A1` holds `=SUM(Jan:Mar!A1)` and the user deletes `Feb`
- **THEN** the sheet goes, and `Sum!A1` keeps its text

### Requirement: Copy and paste in the workbook

The editor SHALL paste a copied range at the active cell with its values, formulas moved by the offset, and cell formats, as one transaction and one undo step. The editor SHALL refuse the paste with `paste-reference-outside` when a moved reference would leave the sheet.

#### Scenario: A relative formula

- **WHEN** the user copies `B1` that holds `=A1` and pastes it at `B3`
- **THEN** `B3` holds `=A3` with the cell format of `B1`

#### Scenario: A reference that leaves the sheet

- **WHEN** the user copies `B2` that holds `=A1` and pastes it at `A2`
- **THEN** the editor refuses the paste with `paste-reference-outside`, and `A2` does not change

#### Scenario: A sheet range that reads two ways

- **WHEN** the user copies `C1` that holds `=SUM(A1:S!B2)` and pastes it at `D4`
- **THEN** the editor refuses the paste with `paste-unreadable-formula`, and `D4` does not change

#### Scenario: A same-sheet cut of a sheet range that reads two ways

- **WHEN** the user cuts `C1` that holds `=SUM(A1:S!B2)` and pastes it at `D4` of the same sheet
- **THEN** the editor refuses the paste with `paste-unreadable-formula`, because the check of typed input refuses the text, and `C1` keeps its formula

#### Scenario: A copied formula that fails the check of typed input

- **WHEN** `S!A1` holds the formula `1+`, and the user copies it and pastes it
- **THEN** the editor refuses the paste with `paste-unreadable-formula`, with `S!A1` as the subject

#### Scenario: Undo a paste

- **WHEN** the user pastes a range and then undoes once
- **THEN** every target cell has its value and cell format from before the paste

### Requirement: Copy expiry at a change of a sheet or a cell format

The editor SHALL refuse the paste with `copy-expired` when a copied cell format changed after the copy, or when a sheet that a copied formula names was renamed, moved, or deleted after the copy. A copy with a name that the source sheet scopes SHALL expire at a rename or a delete of the source sheet only for a paste on another sheet. The editor SHALL refuse every later paste of an expired copy with the same code.

#### Scenario: A sheet rename after the copy

- **WHEN** `T!A1` holds `=S!A1`, the user copies it, renames `S`, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A delete and an add of the named sheet after the copy

- **WHEN** `S!A1` holds `=Data!A1`, the user copies it, deletes `Data`, adds a sheet `Data`, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A change of a copied cell format after the copy

- **WHEN** the user makes `A1` bold, copies it, undoes the bold edit, makes `B1` italic, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A rename of the source sheet after the copy of a scoped name

- **WHEN** `S!A1` holds `=Rate`, `S` scopes the name `Rate`, the user copies the cell, renames `S`, and pastes on the sheet `T`
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A paste on the source sheet after the copy of a scoped name

- **WHEN** `S!A1` holds `=Rate`, `S` scopes the name `Rate`, the user copies the cell, renames `S`, and pastes on the renamed sheet
- **THEN** the target cell holds `=Rate`

### Requirement: Copy expiry at a row or column edit

A copy with formulas SHALL expire with `copy-expired` at an insert or a delete of rows or columns on any sheet, and at an undo or a redo of such an edit. A copy with no formula SHALL NOT expire at these edits.

#### Scenario: A row insert after the copy

- **WHEN** `B5` holds `=$A$5`, the user copies it, inserts a row above it, and pastes at `D20`
- **THEN** the editor refuses the paste with `copy-expired`, and `D20` does not change

#### Scenario: A column delete after the copy

- **WHEN** `B5` holds `=$A$5`, the user copies it, deletes column `A`, and pastes at `D20`
- **THEN** the editor refuses the paste with `copy-expired`, and `D20` does not change

#### Scenario: A row insert on another sheet after the copy

- **WHEN** `S!B5` holds `=$A$5`, the user copies it, inserts a row on the sheet `T`, and pastes on `S`
- **THEN** the editor refuses the paste with `copy-expired`, although the formula does not name `T`

#### Scenario: An undo of a row insert after the copy

- **WHEN** the user copies a formula, inserts a row, undoes the insert, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A redo of a row insert after the copy

- **WHEN** the user inserts a row, undoes the insert, copies a formula, redoes the insert, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A row insert after a copy of values

- **WHEN** `A5` holds the number `7`, the user copies it, inserts a row, and pastes at `D20`
- **THEN** `D20` holds `7`

### Requirement: Copy expiry at a sheet edit with a span

A copy with a formula that holds a reference across a span of sheets SHALL expire with `copy-expired` at an add, a rename, a move, or a delete of any sheet, and at an undo or a redo of such an edit.

#### Scenario: A move of a sheet outside a span after the copy

- **WHEN** `S!A1` holds `=SUM(Jan:Mar!A1)`, the user copies it, moves the sheet `Other` that the span does not hold, and pastes
- **THEN** the editor refuses the paste with `copy-expired`, although the formula does not name `Other`

#### Scenario: An add of a sheet after the copy of a span

- **WHEN** `S!A1` holds `=SUM(Jan:Mar!A1)`, the user copies it, adds a sheet, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A rename of a sheet inside a span after the copy

- **WHEN** `S!A1` holds `=SUM(Jan:Mar!A1)`, the user copies it, renames the sheet `Feb`, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A delete of a sheet inside a span after the copy

- **WHEN** `S!A1` holds `=SUM(Jan:Mar!A1)`, the user copies it, deletes the sheet `Feb`, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: An undo of a sheet delete after the copy of a span

- **WHEN** the user deletes the sheet `Feb`, copies `S!A1` that holds `=SUM(Jan:Mar!A1)`, undoes the delete, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

#### Scenario: A redo of a sheet delete after the copy of a span

- **WHEN** the user deletes the sheet `Feb`, undoes the delete, copies `S!A1` that holds `=SUM(Jan:Mar!A1)`, redoes the delete, and pastes
- **THEN** the editor refuses the paste with `copy-expired`

### Requirement: Edits that keep a copy

A cell edit SHALL NOT end a copy, also on a sheet that a copied formula names. An edit that the editor refuses, or that changes nothing, SHALL NOT end a copy.

#### Scenario: A cell edit on a named sheet after the copy

- **WHEN** `T!A1` holds `=S!A1`, the user copies it, types a value in `S!B1`, and pastes at `T!D20`
- **THEN** `T!D20` holds `=S!D20`

#### Scenario: A rename of a sheet that no copied formula names

- **WHEN** the user copies `B1` that holds `=A1+1`, renames another sheet, and pastes
- **THEN** the paste writes `=A2+1` at `B2`

#### Scenario: A move of a sheet out of a span after the copy

- **WHEN** `S!A1` holds `=SUM(Jan:Mar!A1)`, the user copies it, tries to move the sheet `Feb` out of the span, and pastes at `D20`
- **THEN** the editor refuses the move with `sheet-range-blocked`, the sheet order does not change, and `D20` holds `=SUM(Jan:Mar!D20)`

#### Scenario: An edit that changes nothing after the copy

- **WHEN** `B5` holds `=$A$5`, the user copies it, deletes the empty column `F`, and pastes at `D20`
- **THEN** `D20` holds `=$A$5`

### Requirement: Outline of a pending copy or cut

The editor SHALL mark the source range of a pending copy or cut with a dashed outline in the editor overlay. The outline SHALL NOT change the workbook, the canvas paint, or a print. The first Escape on the grid SHALL end a pending copy or cut on any sheet, and the live region SHALL say so. The next Escape SHALL go on to its next use.

#### Scenario: A copy shows the outline

- **WHEN** the user copies `A1:B2`
- **THEN** a dashed outline marks `A1:B2` on the sheet of the copy, and no other sheet shows it

#### Scenario: A paste that leaves the source as it was

- **WHEN** the user copies `A1` and pastes it at `C1`
- **THEN** the outline stays, and a next paste writes the copied cell again

#### Scenario: A paste that changes the source

- **WHEN** the user copies a rich text cell and pastes it at its own source
- **THEN** the outline ends, because the cell holds plain text after the paste

#### Scenario: An edit ends the outline

- **WHEN** the user copies `A1` and edits another cell
- **THEN** the outline ends

#### Scenario: Escape on a copy

- **WHEN** the user copies a formula, presses Escape on the grid, and pastes
- **THEN** the first Escape ends only the outline, and the paste writes the copied formula

#### Scenario: Escape on a cut

- **WHEN** the user cuts `A1`, presses Escape on the grid, and pastes at `C1`
- **THEN** the cut ends, `A1` does not change, and the paste writes only the copied text

#### Scenario: The next Escape goes on

- **WHEN** the user copies `A1` and presses Escape on the grid two times
- **THEN** the second Escape goes on to its next use, and Tab then leaves the grid

#### Scenario: Escape on another sheet after a copy

- **WHEN** the user copies `S!A1`, shows the sheet `T`, presses Escape on the grid, and pastes
- **THEN** the outline ends, the live region says so, and the paste writes the copied cell

#### Scenario: Escape on another sheet after a cut

- **WHEN** the user cuts `S!A1`, shows the sheet `T`, and presses Escape on the grid
- **THEN** the cut ends, the live region says so, and `S!A1` does not change

#### Scenario: A print

- **WHEN** a copy is pending and the user prints the sheet
- **THEN** the print shows no outline

### Requirement: Names in a copy to another sheet

On another sheet, the editor SHALL give a copied name that the source sheet scopes the source sheet prefix, and the copy SHALL then depend on the source sheet for a paste on another sheet. It SHALL refuse with `paste-name-scope` a paste on another sheet of a function name that the source sheet scopes. It SHALL refuse the paste with `paste-name-scope` when a copied or cut formula pasted on another sheet holds a name with no sheet prefix that the target sheet scopes and the source sheet does not.

#### Scenario: A copy of a name that the source sheet scopes

- **WHEN** `S1!A1` holds `=Rate*2+B1`, `S1` scopes `Rate`, and the user copies it and pastes it at `S2!A3`
- **THEN** the pasted cell holds `='S1'!Rate*2+B3`

#### Scenario: A copy of a name that only the target sheet scopes

- **WHEN** `S1!A1` holds `=nm+1`, `S2` scopes `nm`, and the user copies it and pastes it on `S2`
- **THEN** the editor refuses the paste with `paste-name-scope`

### Requirement: Cut

The editor SHALL clear the source of a cut range in the paste transaction, and SHALL refuse the paste of a cut with `cut-expired` when the workbook changed after the cut.

#### Scenario: Cut and paste

- **WHEN** the user cuts `A1` and pastes it at `C1`
- **THEN** `C1` holds the value and cell format of `A1`, and `A1` is empty with the default cell format

#### Scenario: Cut to another sheet

- **WHEN** `S1!B1` holds `=A1`, and the user cuts it and pastes it on `S2`
- **THEN** the pasted cell holds `='S1'!A1`, and a name that `S1` scopes gets the prefix `'S1'!`, because a sheet name with a digit is quoted

#### Scenario: A name that the target sheet scopes

- **WHEN** the cut formula holds a name with no sheet prefix that `S2` scopes and `S1` does not
- **THEN** the editor refuses the paste with `paste-name-scope`, because the name would bind to the name of `S2`

#### Scenario: An edit after the cut

- **WHEN** the user cuts `A1`, edits another cell, and pastes the cut at `C1`
- **THEN** the editor refuses the paste with `cut-expired`, and `A1` and `C1` do not change, and a second paste of the same cut is refused with `cut-expired`

#### Scenario: Another workbook opens

- **WHEN** the user cuts a range, opens another workbook, and pastes
- **THEN** no cell of the other workbook is cleared, and the paste takes the plain-text lane

### Requirement: Paste from outside

The editor SHALL read pasted plain text as tab-separated rows of typed input, and SHALL refuse a paste that holds only HTML.

#### Scenario: Two rows of text

- **WHEN** the clipboard holds the plain text `1<TAB>a` and `2<TAB>b` on two lines and the user pastes at `A1`
- **THEN** `A1` is the number 1, `B1` is the text `a`, `A2` is 2, and `B2` is `b`

#### Scenario: HTML only

- **WHEN** the clipboard holds only `text/html`
- **THEN** the editor refuses the paste with `paste-html`

### Requirement: Clipboard text export

The editor SHALL write a copied range as tab-separated shown text, with an apostrophe before the shown text of any value that starts with `=`, `+`, `-`, `@`, tab, or CR, except the shown text of a number or a date that is a plain signed number, such as `-1,234.50` or `-$1,234.50`. A tab or a line break inside the shown text of a cell SHALL become a space (approximation `copied-line-breaks`). A date with an ISO 8601 form SHALL give text that every cell and number locale reads as the same day.

#### Scenario: A text that looks like a formula

- **WHEN** the user copies a cell with the text `=1+1`
- **THEN** the plain text on the clipboard is `'=1+1`

#### Scenario: A date that does not read back

- **WHEN** the user copies a cell that holds 1 June 2035 with the format `mm-dd-yy`
- **THEN** the plain text on the clipboard is `2035-06-01`, not `06-01-35`

#### Scenario: A copied date with the year first

- **WHEN** the user copies a cell that shows a date with a four-digit year first, such as `2026/12/5`, that reads back to the same day and time
- **THEN** the plain text on the clipboard is the shown text; every other date gives its ISO 8601 edit text

#### Scenario: A copied date in a later section of the format

- **WHEN** the user copies a cell that holds 5 December 2026 with a format whose first section does not show the value (ECMA-376 Part 1, 18.8.31), such as `[=0]"-";mm/dd/yyyy`
- **THEN** the plain text on the clipboard is `2026-12-05`, and a zero in the same format gives `'-`, with the apostrophe of this requirement

#### Scenario: A copied time

- **WHEN** the user copies a cell that holds 5 minutes 30 seconds with built-in format 45 (`mm:ss`, ECMA-376 Part 1, 18.8.30), which shows `05:30`
- **THEN** the plain text on the clipboard is `0:05:30`, and a paste of it stores 5 minutes 30 seconds, also in an editor with another number locale
- **AND** a time whose shown text reads as the same time, to the second, such as `13:45` or `36:00`, gives its shown text
- **AND** a time format that does not show the date or the seconds of the value gives them, such as `2026-12-05 18:00` or `12:00:30`

#### Scenario: A copied duration in a clock format

- **WHEN** the user copies a cell that holds 30 hours (1.25) with a format that shows no day, month, or year, such as `h:mm`, which shows `6:00`
- **THEN** the plain text on the clipboard is `30:00`, because a time of day is a serial under 1 (ECMA-376 Part 1, 18.17.4.2), and a paste of it stores 1.25 in both date systems
- **AND** a value of 10,000 hours or more gives its date and time, and with `[h]:mm` it gives the plain number

#### Scenario: A value in a date format with no ISO 8601 form

- **WHEN** the user copies serial 60 of the 1900 date system, or a date or a time whose format shows a fraction of a second that is not zero
- **THEN** the plain text on the clipboard is the number, such as `60`, with the decimal separator of the number locale of the editor
- **AND** a number with three decimals has no separator, such as `-1125E-3` for -1.125, so every number locale reads the same number

#### Scenario: A number in a date format

- **WHEN** the user copies a negative number that a format with a date or time section shows, such as -0.25 in `[h]:mm;-[h]:mm`, -5 in `m/d/yyyy;@`, or -1.125 in `dd/mm/yyyy;$-0.00" Shortage"`, or a number that a number section of such a format shows, such as 0.125 in `[<1]0.00;dd/mm/yyyy`
- **THEN** the plain text on the clipboard is the exact value, such as `-0.25`, `-5`, `-1125E-3`, or `125E-3`
- **AND** a shown text that reads as the same number, and as no other number in another number locale, such as `(5.0)`, stays

#### Scenario: A value that a date format hides

- **WHEN** the user copies a zero with the format `dd/mm/yyyy;;`, whose section for zeros is empty (ECMA-376 Part 1, 18.8.31)
- **THEN** the text of that cell on the clipboard is empty, as with the format `0;;`, and a paste that uses the copied cells keeps the zero

#### Scenario: A copied date with a time that the cell does not show

- **WHEN** the user copies a cell that holds 5 December 2026 at 18:00 with a format that shows only the date, such as `dd/mm/yyyy` or `yyyy-mm-dd`
- **THEN** the plain text on the clipboard is `2026-12-05 18:00`

#### Scenario: A copied date in a cell with another order

- **WHEN** the user copies a cell that holds 5 December 2026 or 30 December 2026 with built-in format 14, `dd/mm/yyyy`, or `mm/dd/yyyy`, and pastes the plain text into a cell with another of these formats, also in an editor with another number locale
- **THEN** the plain text on the clipboard is `2026-12-05` or `2026-12-30`, and the target cell holds the same day

#### Scenario: A text with a line break

- **WHEN** the user copies a cell with the text `a` and `b` on two lines
- **THEN** the plain text on the clipboard is `a b`, on one row

### Requirement: Clipboard limits

The editor SHALL refuse a copy or a paste that meets a merged range, a paste whose target leaves the grid, and a paste of more cells than the format limit. A copy of more than 16,384 cells, of an array formula, or of a data table SHALL be refused with a copy code.

#### Scenario: A merged target

- **WHEN** the target of a paste meets a merged range
- **THEN** the editor refuses the paste with `merged-range`

#### Scenario: A copy of an array formula

- **WHEN** the user copies a range that holds an array formula
- **THEN** the editor refuses the copy with `copy-array-formula`

#### Scenario: A copy of part of an array formula range without its master cell

- **WHEN** `B1` holds an array formula with the range `B1:C3`, and the user copies `B2:D4`
- **THEN** the editor refuses the copy with `copy-array-formula`, with the sheet and the array formula range `B1:C3` as the subject

### Requirement: Column and row resize

The editor SHALL set a column width or a row height from a drag of a heading edge, as one transaction on pointer up, and SHALL commit nothing for a cancelled drag or a drag that ends at the size it started with.

#### Scenario: Drag a column edge

- **WHEN** the user drags the right edge of the heading of column B to the right and releases
- **THEN** column B has a custom width that matches the new edge, and one undo restores the old width

#### Scenario: Escape during a drag

- **WHEN** the user presses Escape during a drag
- **THEN** no width changes

#### Scenario: A row drag with the whole sheet selected

- **WHEN** the whole sheet is selected and the user drags the bottom edge of a row heading
- **THEN** the editor refuses the edit with `too-many-rows`

#### Scenario: A resize under a drawing that keeps its size

- **WHEN** a `xdr:twoCellAnchor` with `@editAs="oneCell"` covers columns B to D, and the user drags the right edge of the heading of column C
- **THEN** the store refuses the edit with `resize-anchor`, with the shape name as the subject, and no width changes

#### Scenario: A resize under a control that keeps its size

- **WHEN** an embedded control anchor with no `@sizeWithCells` covers columns B to D, and the user drags the right edge of the heading of column C
- **THEN** the store refuses the edit with `resize-anchor`, and no width changes

#### Scenario: A resize on a sheet whose drawing part is kept as bytes

- **WHEN** the drawing part of a worksheet names a prefix in `mc:Ignorable` that it does not declare, so the reader keeps it as bytes, and the user drags the right edge of any column heading of that sheet
- **THEN** the store refuses the edit with `resize-anchor`, with no subject and with `causeUnreadable`, and no width changes. The message says that the editor cannot read the drawing of the sheet

#### Scenario: A column width and a call to CELL

- **WHEN** a cell formula or a defined name calls `CELL` or a macro function `GET.*`, and the user sets the width of a column
- **THEN** the cached results are marked stale, because `CELL("width")` and `GET.CELL` read the width, and the saved workbook asks for a full calculation on load

#### Scenario: A row height and a call to GET.CELL

- **WHEN** a defined name calls a macro function `GET.*`, such as `GET.CELL`, and the user sets the height of a row
- **THEN** the cached results are marked stale, because `GET.CELL` reads the row height, and the saved workbook asks for a full calculation on load

#### Scenario: A row height and a call to CELL

- **WHEN** a cell formula calls `CELL` and no formula calls a macro function `GET.*`, and the user sets the height of a row
- **THEN** the cached results stay current, because no result of `CELL` depends on a row height

### Requirement: Column and row fit to content

The editor SHALL fit a column or a row to its content on a double-click on its heading edge, as one transaction and one undo step. A selection of whole columns or rows that holds the edge SHALL fit each of them. A hidden column or row SHALL keep its size, and a fit that changes no size SHALL commit nothing.

#### Scenario: Fit a column to its widest text

- **WHEN** column B holds a text wider than the column, and the user double-clicks the right edge of the heading of column B
- **THEN** column B has the width at which the text shows in full at each zoom step from 50% and at the current zoom
- **AND** column B has `@customWidth`, and one undo restores the old width

#### Scenario: Fit a row whose height was set by hand

- **WHEN** row 1 has `@ht="60"` and `@customHeight="1"`, and the user double-clicks the bottom edge of the heading of row 1
- **THEN** row 1 has the automatic height of its content as `@ht`, without `@customHeight`, so a later font change or value edit fits it again

#### Scenario: Fit a band of whole columns with a hidden column

- **WHEN** columns B to D are selected, column C is hidden, and the user double-clicks the right edge of the heading of column D
- **THEN** columns B and D fit their content, column C keeps its size and stays hidden, and one undo restores both widths

#### Scenario: Fit a column that fits already

- **WHEN** the user double-clicks the right edge of a column heading a second time
- **THEN** no width changes, and the editor adds no undo step

### Requirement: Protection and view mode

The store SHALL refuse with `locked` an edit of this change that the protection does not allow: a paste that gives a cell a new cell format on a sheet that locks formatting cells (lock `format`), a column width or a row height on a sheet that locks it (lock `size`), and a sheet op on a workbook that locks its structure (lock `workbook`). In view mode, the editor SHALL refuse every command of this change that writes with `view-mode`, and SHALL keep copy available.

#### Scenario: A paste of a new format on a sheet that locks formatting

- **WHEN** the sheet is protected without `formatCells="0"`, and the user pastes a copy whose cell format differs from the format of the target cell
- **THEN** the store refuses the paste with `locked` and the lock `format`, and the cell keeps its value and format

#### Scenario: A paste in the same format on a sheet that locks formatting

- **WHEN** the sheet is protected without `formatCells="0"`, and the user pastes a copy of an unlocked cell into an unlocked cell with the same cell format
- **THEN** the paste applies

#### Scenario: A resize on a sheet that locks column formatting

- **WHEN** the sheet is protected without `formatColumns="0"`, and a script sets the width of a column
- **THEN** the store refuses the edit with `locked` and the lock `size`, and the column heading shows no resize edge

#### Scenario: A sheet op on a workbook that locks its structure

- **WHEN** `x:workbookProtection/@lockStructure` is true, and the user adds, renames, deletes, or moves a sheet
- **THEN** the store refuses the op with `locked` and the lock `workbook`, and the sheet tabs show the add button and the edit rows of the sheet menu as disabled

#### Scenario: View mode

- **WHEN** the editor is in view mode
- **THEN** the add button and the edit rows of the sheet menu are disabled, a heading edge starts no resize, a cut and a paste are refused with `view-mode`, and a copy applies

### Requirement: Cell protection in a cut and a paste

The store SHALL refuse with `locked` and the lock `cell` a paste into a locked cell, and a new cell format that changes the `@locked` or `@hidden` protection of a cell on any protected sheet, whatever `@formatCells` states. The editor SHALL refuse at the cut, with `locked` and the command `cut`, a cut whose source the paste could not clear: a locked cell that holds content (lock `cell`), or a sheet that locks formatting (lock `format`).

#### Scenario: A paste into a locked cell

- **WHEN** the sheet is protected, and the user pastes a copy into a locked cell
- **THEN** the store refuses the paste with `locked` and the lock `cell`, and the message names the paste

#### Scenario: A new cell format that unlocks a locked cell

- **WHEN** the sheet is protected with `formatCells="0"`, and a script gives a locked cell an unlocked cell format and then writes the cell in one transaction
- **THEN** the store refuses the transaction with `locked` and the lock `cell`, and the cell keeps its value and format

#### Scenario: A cut of a locked cell that holds content

- **WHEN** the sheet is protected, and the user cuts a locked cell that holds content
- **THEN** the editor refuses the cut with `locked`, the lock `cell`, and the command `cut`, and the cell keeps its content

#### Scenario: A cut on a sheet that locks formatting

- **WHEN** the sheet is protected without `formatCells="0"`, and the user cuts an unlocked cell
- **THEN** the editor refuses the cut with `locked`, the lock `format`, and the command `cut`

### Requirement: Cell protection in a clear

The paste of a cut SHALL clear only the source cells that it does not write. On a protected sheet, a clear of formats SHALL keep the `@locked` and `@hidden` protection of each cell, with format 0 and the protection of the cell.

#### Scenario: A cut moved over its own cells

- **WHEN** the sheet is protected with `formatCells="0"`, the user cuts the unlocked cells `B1:C1`, and pastes at `C1`
- **THEN** the paste applies, `C1:D1` hold the moved values, `B1` holds nothing, and each of the three cells stays unlocked

#### Scenario: A clear of formats keeps the protection

- **WHEN** the sheet is protected with `formatCells="0"`, and a clear of formats meets an unlocked cell whose format is not format 0
- **THEN** the cell gets format 0 with `locked="0"`, a record that the clear appends when none holds it, and the cell stays writable

#### Scenario: A clear of formats and a call to CELL

- **WHEN** `A1` holds `=CELL("format",B2)`, and a clear of formats removes the cell format of `B2`
- **THEN** the cached results are marked stale, and the saved workbook asks for a full calculation on load

### Requirement: Hidden cells in a selection

A clear, a format, a decimal step, a copy, a cut, and a paste of the editor SHALL change and export only the cells that the grid shows, in one undo step. A row that a filter hides and a row or a column that a user hides SHALL follow one rule (`x:row/@hidden` and `x:col/@hidden`, ECMA-376 Part 1, 18.3.1.73 and 18.3.1.13). A command that cannot do so SHALL be refused before it changes a cell. The typed ops of the store SHALL still apply to each cell of their range.

#### Scenario: A clear in a filtered list

- **WHEN** a filter hides rows 3 to 5, the user selects `C2:C6`, and presses Delete
- **THEN** `C2` and `C6` are empty, `C3:C5` keep their content after a save and a reopen, and one undo restores both cells

#### Scenario: A paste in a filtered list

- **WHEN** a filter hides rows 3 to 5, and the user pastes two lines of text at `C2`
- **THEN** the lines go to `C2` and `C6`

#### Scenario: A copy and a cut in a filtered list

- **WHEN** a filter hides rows 3 to 5, and the user copies or cuts `C2:C6`
- **THEN** the clipboard holds two rows, and the paste of the cut clears only `C2` and `C6`

#### Scenario: Rows before a frozen band

- **WHEN** a frozen band starts at row 10, no record hides rows 1 to 5, and the user selects `A1:D5` and deletes its rows
- **THEN** the rows are deleted, because they are only out of the window

#### Scenario: A format of several ranges in a filtered list

- **WHEN** hidden rows split `A1:A40` and `C1:C40` into 40 parts, and the user makes them bold
- **THEN** each shown cell of both ranges is bold, and one undo restores them

#### Scenario: An outside border around a split range

- **WHEN** a filter hides rows 3 to 5, and the user puts an outside border around `A2:A6` and `C2`
- **THEN** the editor refuses it with `hidden-ranges`

#### Scenario: The cost of many parts

- **WHEN** hidden rows split a cut, a clear, or a format into many parts
- **THEN** the work grows with the rows and cells of the sheet, not with their number times the number of parts
- **AND** it does not grow with the number of merged ranges times the number of array formula ranges

#### Scenario: A clear that is too large

- **WHEN** hidden rows split a selection into more than 32 parts with more than 16,384 values
- **THEN** a clear is refused with `hidden-ranges`, and the clear controls are disabled with that reason

#### Scenario: A clear in a connected session

- **WHEN** a clear or a paste needs more than 1,024 operations in a connected session
- **THEN** the editor refuses it with `command-too-large` and sends nothing
- **AND** a smaller clear says that hidden cells stayed only after the writer confirms it

#### Scenario: A clear while a connected edit waits

- **GIVEN** a connected editor, a selection that hidden rows split into more than 32 parts, and a shown cell that the last receipt left empty
- **WHEN** an entry in that cell waits for its receipt, and the user clears the selection
- **THEN** the clear also names that cell, so the cell is empty after both receipts (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4), and one undo gives the entry back
- **AND** the clear names no hidden cell, and no other empty cell
- **AND** while an undo or a redo waits, the clear names each shown cell, and past 1,024 of them it is refused with `command-too-large` before anything is sent
- **AND** on a protected sheet, the clear names no locked empty cell, because no waiting command can fill it, and such cells do not count toward the limit

#### Scenario: A clear and a cut on a protected sheet

- **GIVEN** a protected sheet (`x:sheetProtection/@sheet`, `CT_SheetProtection`, ECMA-376 Part 1, 18.3.1.85), and a selected range that hidden rows split
- **WHEN** a shown cell of the range is locked (`x:protection/@locked`, `CT_CellProtection`, 18.8.33) and empty, and each shown value is in an unlocked cell
- **THEN** a clear or a cut leaves out the locked empty cell and applies to the values, also when that cell is a part alone, and the clear control is enabled
- **AND** a shown locked cell with a value refuses the command with `locked`, and a connected editor sends nothing
- **AND** a selected range that is one locked cell is refused with `locked`, as with no hidden row

#### Scenario: A selection that shows no cell

- **WHEN** each selected cell is in a hidden row or column
- **THEN** the command is refused with `hidden-cells`, and nothing is changed or copied

#### Scenario: A delete or a merge that would remove hidden content

- **WHEN** the user deletes rows with a hidden row between them, or merges a range with a value in a hidden cell
- **THEN** the editor refuses it with `hidden-delete` or `hidden-merge`

### Requirement: The active cell that a sheet opens with

A sheet SHALL open with a cell that shows as its active cell when `x:selection/@activeCell` (`CT_Selection`, ECMA-376 Part 1, 18.3.1.78) names a cell in a hidden row or column. The active range SHALL give that cell when it shows one. Otherwise the sheet SHALL give the next shown row and column, or the last ones before the stored cell. The open SHALL NOT change the workbook.

#### Scenario: A saved filtered list

- **WHEN** a file states `A6` as the active cell, a filter hides rows 6 to 8, and the user opens the file and types `7` and Enter
- **THEN** `A9` is active after the open and holds 7 after the entry, and `A6` keeps its value after a save and a reopen
- **AND** a save with no edit keeps `activeCell="A6"`

#### Scenario: A change of the sheet

- **WHEN** the user shows another sheet whose stored active cell is hidden
- **THEN** a cell that shows is active, and a later return to the sheet keeps the selection that the user made

#### Scenario: The cost of the search

- **WHEN** a sheet opens with a hidden active cell
- **THEN** the search reads each stored hidden row at most once, and never each row that a range names

### Requirement: Entry in a hidden active cell

A typed entry in an active cell in a hidden row or column, or under a merged range that does not start at that cell, SHALL be refused with `hidden-entry` before an edit opens. A selection or a write from code SHALL keep the cell that it names. A range that the user types in the name box SHALL make its first cell that shows active, and SHALL keep the typed corner as the anchor.

#### Scenario: A sheet that shows no cell

- **WHEN** each row of the sheet is hidden, and the user types in the grid, uses an input method, or types in the formula bar
- **THEN** the editor refuses the entry with `hidden-entry`, names the cell, and changes nothing

#### Scenario: A deliberate selection of a hidden cell

- **WHEN** the user goes to a hidden cell with the name box, or an undo or a new row height leaves a hidden cell active
- **THEN** that cell stays active, a typed entry is refused with `hidden-entry`, and a pending cut stays

#### Scenario: Whole rows, whole columns, and the whole sheet

- **WHEN** row 1 is hidden, and the user presses a column heading or Mod+A, and types
- **THEN** the entry goes to the first cell of the selection that shows

#### Scenario: Whole rows over a merged title with a hidden first column

- **WHEN** columns A and B are hidden, `B1:D1` is a merged range, and the user selects `1:1`, `1:2`, or the whole sheet, and types
- **THEN** `B1` is active and takes the entry (`x:mergeCells`, ECMA-376 Part 1, 18.3.1.55), and the selection stays

#### Scenario: Whole columns over a merged title with a hidden first row

- **WHEN** rows 1 and 2 are hidden, `A2:A4` is a merged range, and the user selects `A:A` and types
- **THEN** `A2` is active and takes the entry, and the selection stays

#### Scenario: Whole rows that cut a merged range

- **WHEN** column A is hidden, `B1:D2` is a merged range, and the user selects `2:2` and types
- **THEN** `E2` is active and takes the entry, because `B1` is outside row 2

#### Scenario: The shown row of a merged title

- **WHEN** row 1 is hidden, `A1:D2` is a merged range, and the user presses the heading of row 2 and types
- **THEN** `E2` takes the entry, and no value goes into `A2` under the title

#### Scenario: Whole rows that show only a merged title from another row

- **WHEN** row 1 and every column after D are hidden, `A1:D2` is a merged range, and the user selects row 2 and types in the grid, uses an input method, or types in the formula bar
- **THEN** the editor refuses the entry with `hidden-entry`, and the values, the undo history, and the revision do not change (`x:mergeCells`, ECMA-376 Part 1, 18.3.1.55)
- **AND** a press on the title selects `A1`, which takes an entry

#### Scenario: A typed range whose first cell is hidden

- **WHEN** rows 6 to 8 are hidden, and the user types `A6:C10` in the name box, then `1` and Enter
- **THEN** `A9` holds 1, `A10` is active, and the selection stays `A6:C10`

### Requirement: Enter and Tab after a refused entry

After an entry that is refused with `hidden-entry`, Enter, Shift+Enter, Tab, and Shift+Tab SHALL keep the active cell, the selection, and the refusal, in the grid and in the formula bar, and SHALL announce the refusal again. They SHALL move again after a key that only moves, a press, a reference, or a dismissal of the refusal. Escape SHALL keep the refusal, and the next Tab SHALL then leave the grid.

#### Scenario: Two values after a press on a heading

- **WHEN** row 1 and every column after D are hidden, `A1:D2` is a merged range (`x:mergeCells`, ECMA-376 Part 1, 18.3.1.55), `A3` holds 31, and the user presses the heading of row 2 and types `7`, Enter, `8`, Enter
- **THEN** the editor refuses both entries, row 2 stays selected with the refusal, and `A3` holds 31

#### Scenario: The user goes on

- **WHEN** an entry in row 2 was refused, and the user presses the down arrow, and then types `9` and Enter
- **THEN** `A3` holds 9

#### Scenario: Enter after Escape

- **WHEN** an entry in the hidden cell `A3` and then Enter were refused, and the user presses Escape and then Enter in the grid
- **THEN** `A3` stays active, and the live region says the refusal again, because Escape put other words there

#### Scenario: Enter in a hidden row with no refused entry

- **WHEN** rows 2 to 5 are hidden, and the user types `A3` in the name box and then presses Enter two times
- **THEN** the first Enter selects `A3`, and the second Enter makes `A6` active

### Requirement: Whole rows and columns in a list of references

A list of references in the name box SHALL select each whole row or column that it names (`A1-row` and `A1-column`, ECMA-376 Part 1, 18.17.2.3.1), as one such reference alone does, and SHALL NOT add the rows or columns that a merged range reaches.

#### Scenario: A row under a merged title

- **WHEN** row 1 and every column after D are hidden, `A1:D2` is a merged range, and the user types `4:4 2:2` in the name box and then types a value
- **THEN** rows 4 and 2 are selected, and the entry is refused with `hidden-entry`

### Requirement: Keys past hidden rows and columns

A key that moves the active cell SHALL NOT leave it on a hidden cell while a cell shows in its direction, however many rows or columns are hidden (`x:row/@hidden` and `x:col/@hidden`, ECMA-376 Part 1, 18.3.1.73 and 18.3.1.13). When no row or column shows in its direction, the active cell SHALL stay. Shift with a move key SHALL keep a hidden corner of the range that it extends.

#### Scenario: Arrows across a long hidden run

- **WHEN** rows 2 to 5000 are hidden, and the user presses the down arrow in `A1`, and then the up arrow
- **THEN** `A5001` is active, and then `A1`

#### Scenario: Shift with an arrow after a reference to a whole row

- **WHEN** the user types `2:2` in the name box and presses Shift and the down arrow
- **THEN** rows 2 and 3 are selected, and the columns do not scroll

#### Scenario: The cost of a move

- **WHEN** a key passes a run of hidden rows
- **THEN** the search reads each stored row of the run at most once, and after an edit reads again only the rows near the edit

### Requirement: Moves from a merged range with hidden lines

A merged range that shows SHALL count as one cell, also when its top-left cell is in a hidden row or column (`x:mergeCells`, ECMA-376 Part 1, 18.3.1.55). A move from it SHALL go to the nearest row and column that show.

#### Scenario: Enter from a merged title

- **WHEN** columns A and B are hidden, `B1:D1` is a merged range, and the user edits it and presses Enter
- **THEN** `C2` is active, and a typed entry goes there

### Requirement: Enter after Tab in a record with a merged range

In the grid and formula bar, Tab and Shift+Tab SHALL follow the same record row across a merged range. The top-left cell holds the entry (`x:mergeCells`, `CT_MergeCells`, ECMA-376 Part 1, 18.3.1.55). After a Tab move, Enter SHALL select the starting column in the next visible row below the record. If none exists, Enter SHALL keep the active cell and the record row.

#### Scenario: A record that ends on a tall merged range

- **WHEN** `C2:C3` is a merged range, and the user types `1`, Tab, `2`, Tab, `3`, Enter, `4`, Enter from `A2`
- **THEN** `A2` holds 1, `B2` holds 2, `C2` holds 3, and `A3` holds 4

#### Scenario: A record in the lower row of a merged range

- **WHEN** `C2:C3` is a merged range, and the user types `1`, Tab, `2`, Tab, `3`, Enter, `4`, Enter from `A3`
- **THEN** `A3` holds 1, `B3` holds 2, `C2` holds 3, and `A4` holds 4

#### Scenario: A record that goes on past a merged range

- **WHEN** `C2:C3` is a merged range, and the user types `1`, Tab, `2`, Tab, `3`, Tab, `4`, Enter from `A3`
- **THEN** `D3` holds 4, `D2` stays empty, and `A4` is active

#### Scenario: A record in the last row

- **WHEN** the user types `1`, Tab, `2`, Tab, `3`, Enter from `A1048576`
- **THEN** `C1048576` stays active, and `A1048576` holds 1

### Requirement: Enter and Tab inside a selection with hidden cells

Enter and Tab inside a selection SHALL go through each cell of it that shows, and keep the selection. When the selection shows no other cell, they SHALL move as from one cell.

#### Scenario: Two entries across a long hidden run

- **WHEN** rows 2 to 5000 are hidden, and the user selects `B:B` and types `1`, Enter, `2`, Enter
- **THEN** `B1` holds 1, `B5001` holds 2, and the selection stays

#### Scenario: A selection that shows one cell

- **WHEN** rows 2 to 5 are hidden, and the user selects `A1:A5` and types `1`, Enter, `2`, Enter
- **THEN** `A1` holds 1, and `A6` holds 2

### Requirement: Sheet tab moves

The sheet tabs SHALL move a sheet past the next visible tab, so a hidden sheet between two tabs never takes a move.

#### Scenario: A hidden sheet between two tabs

- **WHEN** the sheets are `A`, hidden `H`, and `B`, and the user moves `A` right
- **THEN** the sheet order is `H`, `B`, `A`
