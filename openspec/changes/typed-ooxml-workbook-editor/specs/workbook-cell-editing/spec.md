## Purpose

Apply typed edits safely. Preserve protected content and refuse changes that the editor cannot verify or undo.

## ADDED Requirements

### Requirement: Cell value edits through ops

The editor SHALL turn every cell edit into typed store ops, with one undo step for each user action, and SHALL refuse an edit that it cannot express.

#### Scenario: Type a number

- **WHEN** a user types `42` into `B3` and confirms
- **THEN** the store holds a numeric cell `B3` with the value `42`, and one undo restores the previous cell

#### Scenario: A leading quote

- **WHEN** a user types `'42` into `B3` and confirms, and then types a lone `'` into `B4` and confirms
- **THEN** `B3` holds the text `42`, and `B4` is empty: a lone quote stores no empty shared string item

#### Scenario: Type a number form

- **WHEN** a user types `12%`, `$5.50`, `1,234.5`, `1 1/2`, `2026-11-12`, or `13:45` into an empty cell with the General format and confirms
- **THEN** the store holds a numeric cell with no `t="s"`: 0.12, 5.5, 1234.5, 1.5, the date serial in the date system of the workbook (ECMA-376 Part 1, 18.17.4.1), or the fraction of a day
- **AND** the cell takes the number format of the form in the same transaction: a built-in format of Part 1, 18.8.30, or a custom code, such as the code of a currency amount or of an elapsed time with no seconds
- **AND** one undo restores the value and the format

#### Scenario: A number form and the cell format

- **WHEN** a user types `12%` into a cell with a number format other than General, into a cell with the Text format (`@`), and into an unlocked General cell of a sheet whose protection does not allow formatting cells
- **THEN** the first cell holds 0.12 and keeps its number format, the second cell holds the text `12%`, and the third cell holds 0.12 and keeps the General format; no edit is refused
- **AND** in a workbook whose list of cell formats holds `MAX_STYLE_RECORDS` (64,000) records, a cell holds 0.12 and keeps its format, and the edit is not refused

#### Scenario: A date in the order of the number locale

- **WHEN** a user types `11/12/2026` into a cell with the General format or a built-in date format, with a number locale whose short date (built-in format 14) orders the month first, and with one whose short date orders the day first
- **THEN** the cell holds the serial of 12 November 2026 with the first locale, and of 11 December 2026 with the second
- **AND** with a locale whose short date gives no day and month order, the text stays text, and only an ISO 8601 date reads as a date
- **AND** `1.2.10` reads as a date only with a locale whose short date uses `.`

#### Scenario: A date in the order of the cell format

- **WHEN** a user types or pastes `05/12/2026` as plain text into a cell whose `x:numFmt/@formatCode` (`CT_NumFmt`, ECMA-376 Part 1, 18.8.30) is `dd/mm/yyyy`, with any number locale
- **THEN** the cell holds the serial of 5 December 2026 in the date system of the workbook, and keeps its number format
- **AND** `2026-12-05` gives the same serial, and `12/30/2026` stays text, because no other order is tried
- **AND** a format that shows a month name, that shows the year first for an entry with the year last, or whose sections state different orders gives no order, so the number locale orders the date
- **AND** an entry with a leading apostrophe, or in a cell with the Text format, stays text

#### Scenario: Re-edit a typed date, time, or percent

- **WHEN** a user types `2026-11-12`, `13:45`, or `12%` into a General cell, confirms, and presses F2 on the cell
- **THEN** the cell editor shows `2026-11-12`, `13:45`, or `12%`, and Enter on the unchanged text writes nothing

#### Scenario: A typed error literal

- **WHEN** a user types `#N/A` into a General cell and confirms
- **THEN** the cell holds the text `#N/A`, not an error value (`t="e"`)

#### Scenario: Text that looks like a number or a date

- **WHEN** a user types or pastes `1,2`, `1.166,67`, `2026-02-31`, or `30 Nov 2026` with a number locale that does not read it, into a cell whose number format (`x:numFmt/@formatCode`, `CT_NumFmt`, ECMA-376 Part 1, 18.8.30) shows numbers, dates, or times, or into a General cell under a stored number
- **THEN** the cell holds the text as entered (`x:c/@t`, `ST_CellType`, Part 1, 18.18.11), and each other cell of the paste holds its own value: the editor guesses no value and refuses nothing
- **AND** the status strip names the cell, says that totals can leave it out, and shows a form that the locale reads and that fits the number format of the cell: `18.30` in an `h:mm` cell (built-in id 20, 18.8.30) asks for a time such as `18:30`, never for a date or an amount, and a percent cell asks for a percent
- **AND** the notice ends when no such cell of the sheet holds its text, or when the user enters the text with a leading apostrophe
- **AND** an apostrophe before the text that the cell holds ends the notice at each step that holds the text, so no undo or redo of another edit gives it back
- **AND** a cell that gets the Text format (`@`, built-in id 49, 18.8.30) gives no notice while it has that format, and an undo of the format gives the notice back
- **AND** undo and redo show the notice of the step that they give back: an undo of the entry ends it, an undo of a correction or of a clear gives it again, and a redo of that edit ends it
- **AND** `12/30/2026` in a cell whose format is `dd/mm/yyyy` gives the notice, because it stays text
- **AND** a paste that also leaves data below a table (`x:table/@ref`, `CT_Table`, Part 1, 18.5.1.2) gives both notices, and a redo of the paste gives both again; the short text beside the notice of the table still names the problem and counts the other cells
- **AND** a value that also replaces a formula in a calculated column (`x:calculatedColumnFormula`, `CT_TableFormula`, Part 1, 18.5.1.1) gives that notice too, after the notice of the table and before the notice of the text, which stays after the next change
- **AND** in a connected editor, the field of an entry is read when its receipt applies, so each entry of a list that waits for its receipts gives the notice, and a refused entry gives none
- **AND** a label such as `N/A`, an entry with a leading apostrophe, and an entry in a cell with the Text format give no notice

#### Scenario: An equal value while a connected edit waits

- **GIVEN** a connected editor with commands that wait for their receipts, and text that equals the confirmed content of a cell
- **WHEN** a user pastes or enters that text, and no waiting command changes the cell
- **THEN** the editor writes nothing to the cell, so a paste of a block keeps the runs of a rich text (`CT_Rst`, ECMA-376 Part 1, 18.4.8), an error (`x:c/@t="e"`, `ST_CellType`, 18.18.11), the stored result of a formula (`x:v`, 18.3.1.96), and an array formula (`x:f/@t="array"`, `CT_CellFormula`, 18.3.1.40), as it does when nothing waits
- **AND** when a waiting edit, clear, undo, or redo changes the cell, the editor sends the text, so the entry is not lost
- **AND** each cell of a waiting edit counts as changed, also when the undo of that edit waits, because the edit can land without the undo
- **AND** an equal text never goes to a cell in an array formula or data table range (`x:f/@t` and `@ref`, `CT_CellFormula`, 18.3.1.40), because the writer refuses each edit that meets such a range, so no waiting command can change the cell

#### Scenario: An edit that cannot be expressed

- **WHEN** a user edits a cell inside a preserved array formula range
- **THEN** the editor refuses the edit with a typed reason, the cell does not change, and no undo step is added

#### Scenario: Keep the children that an edit does not replace

- **WHEN** a cell holds an element in another namespace, `x:extLst`, or content that the schema does not allow, and a user edits, clears, or pastes over its value
- **THEN** the saved cell keeps each such child in its place, and the new value takes the place of the old `x:f`, `x:v`, and `x:is`
- **AND** an `mc:AlternateContent` child whose branches each hold `x:v` or `x:is` and nothing else is replaced with the value, and an empty `mc:AlternateContent` child is kept

#### Scenario: Refuse an edit of a cell with another form of its value

- **WHEN** a cell holds other markup compatibility content, such as an `x:f` in `mc:AlternateContent`, or an element in another namespace that holds `x:f`, `x:v`, or `x:is`, and a user edits or pastes over it, or clears or cuts it while it holds a value in some form
- **THEN** the editor refuses the command with `cell-alternate-content` and the sheet and cell as the subject, such as `Data!B5`, and the cell does not change
- **AND** a cut of a cell whose only value is in an `mc:AlternateContent` child is refused with `cut-wrapped-value` and the sheet and cell as the subject, because the copy cannot carry that value
- **AND** a cut of a cell whose formula is inside `mc:AlternateContent` is refused with `copy-wrapped-formula` and the sheet and cell as the subject, as its copy is
- **AND** the refusal of a clear, a cut, a paste, or a merge names that command
- **AND** the editor opens no cell editor on that cell, and Clear contents and Clear all are disabled while the selection holds it with a value

#### Scenario: Refuse the commit of an open cell edit

- **WHEN** the commit of an open cell edit is refused with `shared-formula` or `cell-alternate-content`
- **THEN** the cell editor stays open with the typed text, the cell does not change, and the refusal has the command `commit`
- **AND** the message tells the user to cancel the cell edit, and does not tell the user to edit another cell

#### Scenario: A message that comes between two entries

- **GIVEN** a workbook whose results wait for a calculation after the first edit, in the packaged editor of each adapter, with `E5` and `D6` in view
- **WHEN** a user types `12.6` into `D5`, presses Enter, clicks where `E5` was before the message came, types `9`, and presses Enter
- **THEN** `D5` holds `12.6`, `E5` holds `9`, and `E4` keeps its value: the active cell of each entry (`x:selection/@activeCell`, `CT_Selection`, ECMA-376 Part 1, 18.3.1.78) is the cell that the user aimed at
- **AND** the message is directly below the grid, in room that the editor keeps there also with no message: one line, or two lines in an editor narrower than 900 pixels
- **AND** the grid keeps its place, its height, and its scroll position when a message comes, changes, gets longer, or goes, so the result is the same when `D6` is in the last visible row
- **AND** a press on the message or its empty room selects no cell, and the message keeps its live status nodes

#### Scenario: Enter at the end of the visible rows

- **WHEN** a user presses Enter in the last row that shows whole
- **THEN** the grid scrolls to show the next active cell, with or without a message

#### Scenario: A message that does not fit

- **WHEN** a refusal or a notice is too long for its room, or shows its short text beside another message
- **THEN** the strip shows a button with a localized name, F6 reaches it from the grid and from the refused cell edit, and a mouse press on it leaves the focus on the grid
- **AND** the button opens the full text over the grid, the grid keeps its height and its scroll position, and the text does not cover the active cell or its open cell editor
- **AND** Escape closes the full text and keeps an open cell edit, and a press on a cell closes the full text and selects that cell

#### Scenario: A refused edit while a warning shows

- **GIVEN** a warning that formula results can be out of date, a warning about the connection, or both, in the packaged editor of each adapter
- **WHEN** the editor refuses an edit, with a reason of any length, in an editor from 320 pixels wide, also at a browser zoom that gives that width
- **THEN** the start of the reason and the first sentence of each warning show together, and the strip keeps its height
- **AND** a warning whose full text does not fit shows its short text, its live node keeps the full text, and the button opens every full text
- **AND** the other notices give up their room first

#### Scenario: A layout of a host with the messages at another place

- **GIVEN** a layout with the status message above the grid, or below it in an element of the host
- **WHEN** a message comes
- **THEN** the strip takes the room that the message needs, and takes none when it is empty
- **AND** a message that comes while a mouse button is down on the grid covers no cell and takes its room after the release only, and a double-click whose cell the message then covers edits that cell

#### Scenario: A refused edit while an on-screen keyboard is open

- **WHEN** the editor refuses the commit of an open cell edit, and an on-screen keyboard or the end of the window hides the message below the grid
- **THEN** the reason goes up over the grid into the part of the window that shows, shows in full, does not cover the open cell editor, and goes back when the keyboard closes
- **AND** the other notices stay below the grid, so they cover no cell

#### Scenario: Overwrite a shared formula master

- **WHEN** `B1` is the master of a shared formula over `B1:B5` and a user types `7` into `B1`
- **THEN** `B2` to `B5` each hold their own formula text, `B1` holds `7`, and the saved part has no shared formula child without a master

#### Scenario: Clear a range

- **WHEN** a user clears `A1:C3`
- **THEN** the values and formulas of the cells in that range are removed, their cell formats stay, and one undo restores them

#### Scenario: The selection after undo and redo

- **WHEN** a user deletes the selected column `B`, selects `Z400` on another sheet, and undoes the deletion
- **THEN** the editor shows the first sheet, selects column `B` with the active cell it had before the deletion, scrolls that active cell into view, and announces the undo, the sheet, and the selection once; a redo selects the selection after the deletion in the same way, and an edit that kept no selection leaves the selection as it is
- **AND** Shift with an arrow after the undo extends the restored range from the anchor and the focus corner that it had before the deletion, and keeps its active cell
- **AND** an undo of an edit on a sheet that is not shown, when the edit kept no selection, keeps the shown sheet and its selection and announces the name of the changed sheet
- **AND** an undo or a redo with an empty history changes nothing and shows the notice "There is nothing to undo." or "There is nothing to redo." once, however often the user presses the key

#### Scenario: The history keys in an open cell editor

- **WHEN** a cell editor is open and the user presses Mod+Z, Mod+Shift+Z, or Mod+Y
- **THEN** the key goes to the input's own undo or redo: the editor stays open, does not cancel the edit, and does not step the store history
- **AND** with no cell editor open, the same keys step the store history

#### Scenario: Toolbar undo with an open cell edit

- **WHEN** a user types `x` over the cell `A1` that holds `Total`, and presses Undo in the toolbar
- **THEN** the editor cancels the edit, `A1` shows `Total`, the history does not move, and the live region announces that the cell edit was cancelled
- **AND** with an open edit whose text is unchanged, Undo closes the edit and steps the history once
- **AND** Undo is enabled while the edit text is changed or the history has a step, and Redo is disabled with the `editPending` reason while the edit text is changed; `redo()` on the editor instance refuses with `edit-pending` before any write
- **AND** typing `1` over a cell that holds `1` counts as changed text, so Undo cancels that edit and does not step an earlier edit
- **AND** while an input method composes, Undo and every command that commits the open edit are refused with `composing`, and the toolbar shows that reason; a host switch to `view` returns `false` with no announcement
- **AND** when the surface closes while an input method composes (detach, destroy, or an adapter unmount), the editor drops the edit, stores nothing, and sets the refusal `edit-dropped` in the snapshot, and the listeners see it before the surface goes
- **AND** when a new workbook starts to load, the editor drops the open edit at once with the refusal `edit-dropped`; while the load runs, the editor shows each refusal with the loading text and announces it; when the load settles, ready or failed, the other refusals clear, and `edit-dropped` (with `editDropped` in the snapshot) stays shown until the next command after the load, done or refused, an edit, or a selection change, or the next load; until the load settles, every command, a save included, is refused with the code `loading`, and a save keeps `command` set to `save`; select, sheet, and zoom changes do nothing, and the toolbar shows the `loading` reason
- **AND** Control or Command and S in the editor runs the save of the toolbar when the toolbar has an `onSave` handler, also when the save control is hidden; a refused save, from the control or the key, also during a load, shows and announces that the workbook was not saved, with the reason, and keeps the refusal with `command` set to `save` in the snapshot

#### Scenario: A number locale change during an open edit

- **WHEN** `A1` holds the number `1.5`, the user presses F2, the host changes the number locale to a decimal comma, and the user presses Enter
- **THEN** the edit reads its text in the locale that it opened with: `A1` stays the number `1.5`, and the revision does not change; the new locale applies to the next edit

#### Scenario: A typed call outside the default input grammar

- **GIVEN** core uses its default grammar without verified extension syntax
- **WHEN** a user types `=LET(x,1,x)` or `=_xlfn.CONCAT(A1,B1)` into a cell and confirms
- **THEN** the editor refuses the edit with `unsupported-function`, because the function is not a predefined function of ECMA-376 Part 1, 18.17.7, and the message names the refused function
- **AND** `=sum(A1:A3)` and a defined name used without `(` are accepted
- **AND** a formula that the workbook holds with a stored-name prefix keeps its stored text through save and reopen

### Requirement: Structural edits move every reference or refuse

Row and column insertion and deletion SHALL move every reference that design D4 lists together, or SHALL refuse the whole edit with a typed reason.

#### Scenario: A preserved part blocks the edit

- **WHEN** a user deletes a column that a preserved conditional formatting range crosses
- **THEN** the store refuses the deletion, names the part, and leaves the workbook unchanged

#### Scenario: A drawing part kept as bytes blocks the edit

- **WHEN** the drawing part of a worksheet names a prefix in `mc:Ignorable` that it does not declare, so the reader keeps it as bytes, and a user inserts a row on that sheet
- **THEN** the store refuses the insertion with `structure-blocked`, names the drawing part, and leaves the workbook unchanged, and the editor disables its row and column insert and delete commands with the reason

#### Scenario: A drawing relationship part kept as bytes blocks the edit

- **WHEN** the relationship part of the drawing of a worksheet is not valid XML, so the reader keeps it as bytes, and a user deletes a column on that sheet
- **THEN** the store refuses the deletion with `structure-blocked`, names the relationship part, and leaves the workbook unchanged

#### Scenario: A formula follows an inserted row

- **WHEN** `C1` holds `=SUM(A1:A10)` and a row is inserted above row 5
- **THEN** `C1` holds `=SUM(A1:A11)` and its result is stale

#### Scenario: A deleted cell under a reference

- **WHEN** `C1` holds `=A5+SUM(A4:A6)` and row 5 is deleted
- **THEN** `C1` holds `=#REF!+SUM(A4:A5)`

#### Scenario: An insertion past the last row

- **WHEN** row 1048576 holds a value and a row is inserted above row 2
- **THEN** the store refuses the insertion and the workbook does not change

#### Scenario: A record inserted inside a filter

- **WHEN** a filter covers `A1:D5`, row 3 is hidden, and a row is inserted above row 4
- **THEN** the filter covers `A1:D6`, row 3 stays hidden, the new row is empty and has the cell formats of the record above it, and one undo step restores the workbook

#### Scenario: A row inserted below the last record of a filter

- **WHEN** a filter covers `A1:D5`, no formula lower on the sheet ends at row 5, and a row is inserted above row 6
- **THEN** the filter still covers `A1:D5`

#### Scenario: A row inserted between a filter and its total

- **WHEN** a filter covers `A1:D5`, `C6` holds `=SUM(C2:C5)`, and a row is inserted above row 6
- **THEN** the store refuses the insertion with `filter-range-end`, names `C6`, and leaves the workbook unchanged

#### Scenario: A filter protects its header, its last record, and its hidden records

- **WHEN** a user deletes the header row of a filter, its only record, or a record in a hidden row
- **THEN** the store refuses the deletion with `filter-header`, `filter-last-record`, or `filter-hidden-record`, and leaves the workbook unchanged

#### Scenario: A running balance would leave out a new record

- **WHEN** a filter covers `A1:D5`, `D3` to `D5` hold the running balance `=D2+C3` as own formulas or as one shared formula, and a row is inserted above row 4
- **THEN** the store refuses the insertion with `filter-record-chain`, names `D4`, and leaves the workbook unchanged

#### Scenario: A total would leave out a new record

- **WHEN** a filter covers `A1:D5`, a cell of any sheet holds the sum of `C2:C4`, and a row is inserted above row 2 or above row 5
- **THEN** the store refuses the insertion with `filter-range-start` or `filter-range-end`, names the cell, and leaves the workbook unchanged

#### Scenario: A total of one record would leave out a new record

- **WHEN** a filter covers `A1:D2`, a cell of any sheet holds the sum of `C2:C2`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names the cell, and leaves the workbook unchanged

#### Scenario: A total that adds other sums of the records

- **WHEN** a filter covers `A1:D5`, column E is empty, `F2` to `F5` hold `=C2-B2` to `=C5-B5`, `H2` holds `=F2`, `H3` holds `=F3+F4+F5`, `H4` holds `=H2+H3`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names `H4`, and leaves the workbook unchanged
- **AND** a row above row 4 gives the same code and names `H3`
- **AND** with the total in `H8` in place of `H4`, a row above row 6 gives the same code, names `H8`, and has `belowFilter`
- **AND** with `=Bank!H2+Bank!H3` in `Report!B2`, or the same formula in a defined name, a row above row 2 gives the same code and names the cell or the defined name

#### Scenario: A total that names the cell of a missing amount

- **WHEN** a filter covers `A1:D5`, column E is empty, `F3` to `F5` hold `=C3-B3` to `=C5-B5`, `F2` is empty, `H3` holds `=F2+SUM(F3:F5)`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names `H3`, and leaves the workbook unchanged
- **AND** it does the same when `F2` holds a typed number, when the total is on another sheet or in a defined name, and when `H2` holds `=F2`, `H4` holds `=F3+F4+F5`, and `H3` holds `=H2+H4`
- **AND** it does the same for a row above row 3 or row 4 when `F3` is the cell with no formula and `H3` holds `=F2+F3+F4+F5`
- **AND** with `F5` empty and `=SUM(F2:F4)+F5` in `H9`, a row above row 6 gives the same code, names `H9`, and has `belowFilter`

#### Scenario: A summary beside a missing amount

- **WHEN** a filter covers `A1:D5`, `F3` to `F5` hold `=C3-B3` to `=C5-B5`, `H2` holds the typed number `5`, `H4` holds `=F4`, `J3` holds `=H2+H4`, and a row is inserted above row 2
- **THEN** the store inserts the row, because one link does not make column H a column of amounts
- **AND** it inserts the row when `H3` holds `=SUM(F$1:F5)`, which takes the new record

#### Scenario: Sums of the records that the store does not count as a total

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A1` holds `=Bank!F2`, `Report!A5` holds `=Bank!F3+Bank!F4+Bank!F5`, `Report!A6` holds `=A1+A5`, and a row is inserted above row 2 of `Bank`
- **THEN** the store inserts the row, because it does not follow parts on another sheet in cells that do not touch
- **AND** it also inserts the row when `H2` holds `=F2`, `H3` holds `=F3`, and `H4` holds `=H2+H3`, because `H4` takes half of the records

#### Scenario: A short list beside its total

- **WHEN** a filter covers `A1:D2`, `F2` holds `=C2-B2`, `H2` holds `=$F$2*2`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names `H2`, and leaves the workbook unchanged
- **AND** it inserts the row when `H2` holds `=F2*2`, `=C2*2`, or `=$C$2*2`, or when `Report!B2` holds `=Bank!$F$2*2`
- **AND** with `=$F$2*2+$F$3*2` in `H2`, it refuses the row too, also while row 3 is empty

#### Scenario: A total of an amount beside the filter

- **WHEN** a filter covers `A1:C5`, `D2` to `D5` hold amounts, `D7` holds `=SUM(D2:D5)`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-range-start` and names `D7`

#### Scenario: A rate beside the filter

- **WHEN** a filter covers `A1:D5`, `H2` holds a rate, `D2` to `D5` hold `=C2*$H$2` to `=C5*$H$2`, and a row is inserted above row 2, 3, 4, or 5
- **THEN** the store inserts the row, and each formula reads the same rate

#### Scenario: A summary beside the list

- **WHEN** a filter covers `A1:E5`, `H2` holds `=SUM(C$1:C$5)`, `H3` holds `=SUM(D$1:D$5)`, `H4` holds `=H2-H3`, and a row is inserted above row 2, 3, 4, or 5
- **THEN** the store inserts the row, and `H4` includes the new record

#### Scenario: A link to the closing balance beside the list

- **WHEN** a filter covers `A1:E5`, `E2` to `E5` hold `=SUM(C$1:C2)` to `=SUM(C$1:C5)`, `H2` holds `=E5`, and a row is inserted above row 5
- **THEN** the store inserts the row, and `H2` includes the new record

#### Scenario: An opening balance would leave out a new record

- **WHEN** a filter covers `A1:D5`, `F2` to `F5` hold `=SUM(C$1:C2)` to `=SUM(C$1:C5)`, `E3` to `E5` hold `=F2` to `=F4`, and a row is inserted above row 4
- **THEN** the store refuses the insertion with `filter-record-chain` and names `E4`

#### Scenario: A balance takes the amounts through another column

- **WHEN** a filter covers `A1:D5`, column E is empty, `F2` to `F5` hold `=C2-D2` to `=C5-D5`, `G3` to `G5` hold `=G2+F2` to `=G4+F4`, and a row is inserted above row 2, 3, 4, or 5
- **THEN** the store refuses the insertion with `filter-record-chain`, and leaves the workbook unchanged

#### Scenario: A balance of net amounts outside the records

- **WHEN** a filter covers `A1:D5`, column E is empty, `F2` to `F5` hold `=C2-D2` to `=C5-D5`, a balance on another sheet or in rows 12 to 15 adds `F2` to `F5` one at a time, and a row is inserted above row 2, 3, 4, or 5
- **THEN** the store refuses the insertion with `filter-record-chain`, names a cell of the balance, and leaves the workbook unchanged
- **AND** a deletion of row 3 is refused with `filter-record-used`

#### Scenario: The last record of a running balance outside the list

- **WHEN** a filter covers `A1:D5`, column E is empty, `F2` to `F5` hold `=SUM(C$1:C2)` to `=SUM(C$1:C5)`, a cell of any sheet or a defined name refers to `F5`, and row 5 is deleted
- **THEN** the store refuses the deletion with `filter-record-used`, names the cell or the defined name, and leaves the workbook unchanged

#### Scenario: A deleted record that holds the total of a group

- **WHEN** a filter covers `A1:D5` on `Bank`, `D3` holds `=SUM(C2:C3)`, `D5` holds `=SUM(C4:C5)`, `Report!B2` holds `=SUM(Bank!D2:D5)`, and row 3 of `Bank` is deleted
- **THEN** the store refuses the deletion with `filter-record-used`, names `Report!B2` and the cell `Bank!D3`, and leaves the workbook unchanged
- **AND** it refuses the deletion of row 5, and accepts the deletion of row 2 or row 4
- **AND** the message says to enter the formula of `Bank!D3` in a record that stays and to clear that cell first

#### Scenario: A deleted record that holds the total for a key

- **WHEN** a filter covers `A1:D5` on `Bank`, `A2` and `A3` hold `1`, `A4` and `A5` hold `2`, `D3` holds `=SUMIF(A$2:A$5,A3,C$2:C$5)`, `D5` holds the same formula with `A5`, `Report!B2` holds `=SUM(Bank!D2:D5)`, and row 3 of `Bank` is deleted
- **THEN** the store refuses the deletion with `filter-record-used`, names `Report!B2` and the cell `Bank!D3`, and leaves the workbook unchanged
- **AND** it refuses the deletion of row 5, and accepts the deletion of row 2 or row 4
- **AND** the outcomes are the same with `SUMIFS`, `SUMPRODUCT`, or whole columns such as `=SUMIF(A:A,A3,C:C)`
- **AND** a share, a condition, a count, or a lookup in another record that names the same amounts is no proof that they stay
- **AND** it accepts each deletion when every record holds the formula with its own key, or, for `SUMIF` and `SUMIFS`, when no other record has the key of the deleted one

#### Scenario: A deleted record that holds the sum of a split payment

- **WHEN** a filter covers `A1:D5` on `Bank`, `E2` holds `=C2+C3`, `E4` holds `=C4`, `E5` holds `=C5`, `Report!B2` holds `=SUM(Bank!E2:E5)`, and row 2 of `Bank` is deleted
- **THEN** the store refuses the deletion with `filter-record-used`, names `Report!B2` and the cell `Bank!E2`, and leaves the workbook unchanged
- **AND** it accepts the deletion when `C3` is empty, or when `Report!B2` holds `=SUM(Bank!C2:E5)`

#### Scenario: Row totals in a long list

- **WHEN** a filter covers 32,000 records with 12 amounts each, two columns hold the sum and the average of the amounts of each record, and a row is inserted above row 1000
- **THEN** the insertion is accepted, and each total still reads its own record

#### Scenario: A running balance that goes on below the filter

- **WHEN** a filter covers `A1:D5`, `D3` to `D8` hold `=D2+C3` to `=D7+C8`, and a row is inserted above row 7
- **THEN** the store refuses the insertion with `filter-record-chain` and names `D7`

#### Scenario: A running balance with the newest record first

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C2:C$5)` to `=SUM(C5:C$5)`, and a row is inserted above row 2
- **THEN** the store inserts the row, and each older balance keeps its value

#### Scenario: A balance that subtracts the newer records from a total

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C$1:C$5)-SUM(C$1:C1)` to `=SUM(C$1:C$5)-SUM(C$1:C4)`, and a row is inserted above row 4
- **THEN** the store refuses the insertion with `filter-range-end`, names `D4`, and leaves the workbook unchanged
- **AND** the same column with `=SUM(C$1:C$5)-SUM(C$1:C2)+C2` to `=SUM(C$1:C$5)-SUM(C$1:C5)+C5` takes the row, and each older balance keeps its value

#### Scenario: A balance that subtracts the later records from a total

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C$1:C$5)-SUM(C3:C$6)` to `=SUM(C$1:C$5)-SUM(C6:C$6)`, and a row is inserted above row 4
- **THEN** the store refuses the insertion with `filter-range-start`, names `D3`, and leaves the workbook unchanged

#### Scenario: A filled balance on another sheet that leaves its own record out

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!J1` holds `=SUM(Bank!C$1:C$5)`, `Report!A2` to `Report!A5` hold `=J$1-SUM(Bank!C$1:C1)` to `=J$1-SUM(Bank!C$1:C4)` or the opening balances `=SUM(Bank!C$1:C1)` to `=SUM(Bank!C$1:C4)`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A4`, and leaves the workbook unchanged
- **AND** it refuses the same column with ranges to `C2` to `C5` too, and names `Report!A3`

#### Scenario: Another statistic beside a filled balance on another sheet

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A2` to `Report!A5` hold the opening balances `=SUM(Bank!C$1:C1)` to `=SUM(Bank!C$1:C4)`, `Report!A9` holds `=SUM(Bank!C$1:C$5)/COUNT(Bank!C$1:C$5)`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A4`, and leaves the workbook unchanged

#### Scenario: A filled column on another sheet that can hold opening balances

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A2` holds `0`, `Report!A3` to `Report!A5` hold `=SUM(Bank!C$2:C2)` to `=SUM(Bank!C$2:C4)`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A4`, and leaves the workbook unchanged
- **AND** the store also refuses it when the same column is filled down to `=SUM(Bank!C$2:C5)` in `Report!A6`, because `0` can be the first opening balance
- **AND** the store also refuses it when `Report!A2` holds a text header

#### Scenario: A filled balance on another sheet with two meanings

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A3` to `Report!A6` hold `=SUM(Bank!C$2:C2)` to `=SUM(Bank!C$2:C5)`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A4` with the kind `unclear-balance`, and leaves the workbook unchanged
- **AND** a header, an empty cell, or `n/a` in `Report!A2`, the names or the dates of the records in column B, or a total below the column does not change this
- **AND** the message calls the cell an opening or closing balance

#### Scenario: Closing balances take a record that is not next to them

- **WHEN** a filter covers `A1:D5` on `Bank`, and `Report!A2` to `Report!A4` hold `=SUM(Bank!C$1:C2)`, `=SUM(Bank!C$1:C4)`, and `=SUM(Bank!C$1:C5)`
- **THEN** the store inserts a row above row 2 or above row 4 of `Bank`, and each balance that ends below the new row includes it

#### Scenario: Opening balances that link to a closing balance

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!B2` to `Report!B5` hold `=SUM(Bank!C$1:C2)` to `=SUM(Bank!C$1:C5)`, `Report!A3` to `Report!A5` hold `=B2` to `=B4`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!B3`, and leaves the workbook unchanged
- **AND** it refuses the insertion with `filter-record-chain` when the balances are in `Bank!G2` to `Bank!G5`, `Report!A3` to `Report!A5` hold `=Bank!G2` to `=Bank!G4`, and column E of `Bank` is empty

#### Scenario: One link to the balance above the new record

- **WHEN** a filter covers `A1:D5` on `Bank`, `Bank!D2` to `Bank!D5` hold `=SUM(C$1:C2)` to `=SUM(C$1:C5)`, `Report!B2` holds `=Bank!D3`, `Report!B3` holds `=Bank!C4`, `Report!B4` holds `=B2+B3`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-record-chain`, names `Report!B2` with the kind `unclear-balance`, and leaves the workbook unchanged
- **AND** it accepts a row above row 2, row 3, or row 5 of `Bank`
- **AND** with `=SUM(C2:C$5)` to `=SUM(C5:C$5)` in `Bank!D2` to `Bank!D5`, a link to `Bank!D4` refuses the row above row 4, and a link to `Bank!D3` accepts it

#### Scenario: The steps of a refused record on another sheet

- **WHEN** a refusal of a new record on `Bank` names `Report!B2`, and the user shows `Report`
- **THEN** the status strip shows the refusal and the place of the new row
- **AND** after the user clears `Report!B2`, it says to insert the row on `Bank`, and after the insertion, it says to enter a formula in `Report!B2` again
- **AND** after the insertion, it gives the formula for a cell that links to `Report!B2` and needs the amount. After the clear and after the insertion, the steps start with a warning to finish before saving. A blank cell can count as 0. The short message keeps the instruction to finish before saving. The full message explains that the file does not keep the steps
- **AND** when `Report!B2` held `=Bank!D3` and the new row is row 4, it gives `=Bank!D4` to count the new row in `Report!B2` and `=Bank!D3` to leave it out, and says to fill `Bank!D4` first while that cell is empty
- **AND** when `Report!B2` held `=SUM(Bank!C4:C$5)`, it gives `=SUM(Bank!C4:C$6)` to count the row and `=SUM(Bank!C5:C$6)` to leave it out
- **AND** when `Report!B2` held `=SUM(Bank!C$1:C$5)-SUM(Bank!C$1:C3)`, it gives `=SUM(Bank!C$1:C$6)-SUM(Bank!C$1:C3)` to count the row and `=SUM(Bank!C$1:C$6)-SUM(Bank!C$1:C4)` to leave it out
- **AND** when more than one reference is next to the new row, or when a range is subtracted from a cell that holds a formula, it gives the old formula with the new row numbers and says to check it
- **AND** before the insertion, the message says that the editor then shows what to enter, and the next step says not to enter the noted formula
- **AND** it ends when `Report!B2` holds a value or a formula that the steps gave to count the row or to leave it out, when the user closes it, or when undo restores the formula

#### Scenario: Cleared formulas that need different texts

- **WHEN** `Bank!D3` holds `=SUM(C2:C3)`, `Bank!D5` holds `=SUM(C4:C5)`, `Report!B2` holds `=SUM(Bank!D2:D5)`, and the user clears the named cells and inserts a row above row 4 of `Bank`
- **THEN** the notice says to enter only its own formulas, because the row numbers changed
- **AND** it gives `=SUM(C2:C4)` and `=SUM(C2:C3)` for `Bank!D3`, and `=SUM(C4:C6)` and `=SUM(C5:C6)` for `Bank!D6`, asks for each one whether the row belongs to that total, and says to count the row in only one of them
- **AND** for a cell whose formula is too long or not certain, it says how the row numbers changed

#### Scenario: A cleared total that adds its amounts in parts

- **WHEN** a filter covers `A1:D5`, `F3` to `F5` hold `=C3*2-C3` to `=C5*2-C5`, `F2` is empty, `H3` holds `=F2+SUM(F3:F5)`, and the user clears `H3`, inserts a row above row 2, and enters `1000` in `C2` and `=C2*2-C2` in `F2`
- **THEN** the notice gives `=F2+F3+SUM(F4:F6)` for `H4` to count the row and `=F3+SUM(F4:F6)` to leave it out, and the first one gives `1140`
- **AND** with `=F2*2+SUM(F3:F5)*2` in `H3`, it gives `=F2*2+F3*2+SUM(F4:F6)*2` and `=F3*2+SUM(F4:F6)*2`
- **AND** before the user clears `H3`, the message gives `=SUM(F$1:F5)`, or the same range with the factor, and says to fill in `F2` of the new row. It gives no range when `F1` holds a number, when the total leaves out a record, or when the parts have different factors

#### Scenario: A cleared formula with no certain answer

- **WHEN** `H3` holds `=F2*2+SUM(F3:F5)*3`, and the user clears it, inserts a row above row 2, and enters the old formula with its new row numbers, `=F3*2+SUM(F4:F6)*3`, in `H4`
- **THEN** the notice first says that this formula does not name row 2, and after the entry it stays and says that the editor cannot confirm that `H4` counts row 2
- **AND** it ends when `H4` takes row 2 in its own text or through another total, when `H4` holds a value, or when the user closes it

#### Scenario: A payment of a new day in a report that adds day totals

- **WHEN** `Bank!D3` holds `=SUMIF(A:A,A3,C:C)`, `Bank!D5` holds `=SUMIF(A:A,A5,C:C)`, `Report!B2` holds `=SUM(Bank!D2:D5)` with the result `150`, and the user clears `Report!B2`, inserts a row above row 2 of `Bank`, and enters `1000` with a new day
- **THEN** the notice says that nothing in column D counts row 2 yet, and gives `=SUMIF(A:A,A2,C:C)` for `Bank!D2` before it gives `=SUM(Bank!D2:D6)` for `Report!B2`
- **AND** after both formulas, the next calculation gives `1150`, also in the saved and reopened workbook, and undo gives the first formulas again
- **AND** with `=SUM(C2:C3)` and `=SUM(C4:C5)` in `Bank!D3` and `Bank!D5`, the notice first asks about `Bank!D4`, and after a no it gives `=C2` for `Bank!D2`
- **AND** when the user enters the formula of `Report!B2` first, the notice says that the amount is missing and gives the formula for `Bank!D2`
- **AND** when `Report!B2` holds `=Bank!D3+Bank!D5`, no cell refuses a row above row 4, and the notice gives the total of the new row and then the sum with that total

#### Scenario: A new payment that two totals count

- **WHEN** `Bank!D3` holds `=SUM(C2:C3)`, `Bank!D5` holds `=SUM(C4:C5)`, `Report!B2` holds `=SUM(Bank!D2:D5)`, and the user inserts a row above row 4 and counts it in `Bank!D3`
- **THEN** the notice gives only `=SUM(C5:C6)` for `Bank!D6`, because `Bank!D3` counts the row
- **AND** when the user counts it in `Bank!D6` too, the notice names both cells and gives the formula that leaves the row out of each one
- **AND** it does the same when the day of the new row changes to a day that has a total

#### Scenario: A changed date in a reopened workbook with day totals

- **WHEN** `Bank!D4` holds `=SUMIF(A:A,A4,C:C)` for the day of the rows 2 to 4, `Bank!D2` is empty, `Report!B2` holds `=SUM(Bank!D2:D6)`, the user opens that saved workbook and changes the date in `Bank!A2` to a day with no total
- **THEN** the notice says that `Report!B2` does not count row 2, and gives `=SUMIF(A:A,A2,C:C)` for `Bank!D2`, and the editor changes no formula
- **AND** after that formula, the next calculation counts each payment one time, also in the next saved and reopened workbook
- **AND** the notice ends when the date is a listed day again, when undo restores it, when the row is deleted, or when the user closes it
- **AND** another listed day in `Bank!A2` gives no notice

#### Scenario: A changed date that gives a payment two totals

- **WHEN** `Bank!D2` holds the total of the only payment of a day, and the user changes the date in `Bank!A2` to a day that has a total in `Bank!D4`
- **THEN** the notice says that row 2 is counted more than once, names both cells, and says to clear `Bank!D2`

#### Scenario: A changed date in the row of a day total

- **WHEN** `Bank!D3` holds `=SUMIF(A:A,A3,C:C)` for the rows 2 and 3, and the user changes the date in `Bank!A3` to a day with no total
- **THEN** the notice says that `Report!B2` does not count row 2, and gives the formula for `Bank!D2`
- **AND** when the user clears `Bank!A3`, the notice asks for a value in that cell

#### Scenario: A changed date that is no evidence of a missing amount

- **WHEN** no total counted the record one time before the change, no formula adds the day totals, a formula already left the record out, or the old and the new date cannot be compared
- **THEN** the change gives no notice about that record or that formula

#### Scenario: A day total that the editor cannot follow

- **WHEN** `Bank!D3` holds `=SUMPRODUCT((A2:A5=A3)*C2:C5)`, `=SUBTOTAL(9,C2:C3)`, a sum of a name, or a sum of `INDIRECT`, `Report!B2` holds `=SUM(Bank!D2:D5)`, and the user inserts a row above row 2 of `Bank`
- **THEN** the message says that the editor cannot check which rows `Bank!D3` counts, does not ask the user to clear a cell, and leaves the workbook unchanged
- **AND** when no formula adds `Bank!D3`, the steps take the row as for other formulas
- **AND** with `=F2*2` in `Bank!H2`, `=SUM(F3:F5)*2` in `Bank!H3`, and `=H2+H3` in `Bank!H4`, the first message for a row above row 2 gives the same reason for `Bank!H3`, and does not ask the user to clear `Bank!H4`

#### Scenario: A new record at another place than the refused one

- **WHEN** `Report!B1` holds `=SUM(Bank!C2:C5)`, a row above row 2 of `Bank` is refused, and the user clears `Report!B1` and inserts a row above row 4
- **THEN** the notice gives `=SUM(Bank!C2:C6)` for `Report!B1`, which counts the new row

#### Scenario: A cleared formula that moves or goes

- **WHEN** the user renames `Bank`, moves `Report!B1` with a row edit, or cuts its formula and pastes it in another cell between the steps
- **THEN** the steps name the present cell, and their formulas name the present sheet
- **AND** a text in the cleared cell ends the wait for its formula
- **AND** a deletion of `Report` ends the wait, also when a new sheet takes its part name, and an undo of the deletion starts it again

#### Scenario: A refused record whose formula the user cannot change

- **WHEN** a refusal of a new record on `Bank` names `Report!B3`, and that cell is locked on a protected sheet, is in a hidden row or column, is on a hidden sheet, or holds an array formula, or the refusal names a defined name
- **THEN** the message and the steps give that reason, and do not ask the user to clear the formula and enter it again
- **AND** the reason is the same after the workbook is saved and opened again, and after an undo and a redo of another edit
- **AND** a refused deletion that names such a cell gives the reason too

#### Scenario: A balance of the new record that the user cannot enter

- **WHEN** column D of `Bank` is hidden, `Report!B2` holds `=Bank!D3`, and the user inserts a row above row 4 of `Bank`
- **THEN** the message says that the new row needs a value in `Bank!D4`, which is in a hidden column, and does not ask the user to clear `Report!B2`
- **AND** it gives the same reason when the merged cells `D3:D4` beside the filter would cover `Bank!D4`
- **AND** when the user clears `Report!B2` anyway, the editor refuses the row with the same reason and asks for the formula again

#### Scenario: A formula in a cell that merged cells cover

- **WHEN** `Report!B2` holds `=Bank!D3`, the merged cells `A2:B2` cover it, `Report!A2` holds a value, and the user inserts a row above row 4 of `Bank`
- **THEN** the message says to unmerge the cells first, and does not ask the user to clear `Report!B2`
- **AND** after the user unmerges them, the steps clear `Report!B2` only, and `Report!A2` keeps its value

#### Scenario: A second record while the formula of the first one is missing

- **WHEN** `Report!B1` holds `=SUM(Bank!C2:C5)`, the user clears it as the steps say, inserts a row above row 2 of `Bank`, enters `1000`, and inserts another row above row 2
- **THEN** the editor refuses the second row with `filter-formula-missing`, names `Report!B1`, and leaves the workbook unchanged
- **AND** after the user enters `=SUM(Bank!C2:C6)`, the store names `Report!B1` again for the second row, and after the same steps the total holds both payments
- **AND** the editor refuses a deleted record and a new record of another filter in the same way, and accepts rows above the list and rows of a sheet with no filter
- **AND** a close of the notice does not end the wait, and the refusal shows the notice again
- **AND** an undo of the clear ends the wait, and a redo of the clear starts it again

#### Scenario: A cleared balance before a locked one

- **WHEN** the user clears `Report!B3` for a new row 4 of `Bank`, and the next refusal names the locked cell `Report!A4` or a defined name
- **THEN** the status strip does not ask for the row. It says to undo the clear or to enter the formula in `Report!B3` again
- **AND** an undo of the clear ends the steps

#### Scenario: A row below a filter that hides every record

- **WHEN** a filter covers `A1:D5`, rows 2 to 5 are hidden, `C7` holds `=SUM(C2:C5)`, and a row is inserted above row 6
- **THEN** the store refuses the insertion, and the message says to insert above the last record that the grid shows, and if the grid shows none, to note the formula, clear it, insert the row, and enter it again with the new row
- **AND** these steps insert the row, and `=SUM(C2:C6)` in `C8` includes its amount
- **AND** the message is the same after the workbook is opened again, and after an undo of the steps

#### Scenario: The steps of a refused record beside the undo history

- **WHEN** the user types a note or an amount below the list, a new record on `Bank` is refused and names `Report!B3`, and the user undoes that entry
- **THEN** the steps stay, a redo of the entry keeps them, and after the user clears `Report!B3` and inserts the row, they give its formulas
- **AND** an undo of the clear ends them while no other cell of the steps is empty, and a redo of the clear shows them again
- **AND** when the refusal names a second cell after the first one is cleared, an undo of the second clear keeps the steps
- **AND** when the entry inserted a row above `Report!B3`, its undo and its redo change the cell that the steps and the refusal name to the new place of the formula, or end the steps when that place is gone
- **AND** when the entry typed the formula of `Report!B3`, its undo leaves only the step that inserts the row
- **AND** no undo or redo brings back steps that the user closed. Only a row edit that waits for their formula shows them again

#### Scenario: A workbook saved between the steps of a refused record

- **WHEN** a refusal names `Report!B3`, and the user clears that cell, saves the workbook, and opens it again
- **THEN** the store accepts the row, the status strip gives no steps, and `Report!B3` stays empty

#### Scenario: A link to a balance that stays without the new payment

- **WHEN** `Report!B3` holds `=SUM(Bank!C$1:C3)`, `Report!A4` holds `=B3`, and the user clears `Report!B3` and inserts a row above row 4 of `Bank`
- **THEN** the status strip gives `=SUM(Bank!C$1:C4)` for a cell that links to `Report!B3` and needs the amount when `Report!B3` does not
- **AND** the editor does not change `Report!A4`

#### Scenario: A late payment and a month-end balance

- **WHEN** `Report!B2` to `Report!B4` hold the month-end balances `=SUM(Bank!C$1:C3)` to `=SUM(Bank!C$1:C5)`, and the user clears `Report!B2` and inserts a row above row 4 of `Bank`
- **THEN** the status strip gives `=SUM(Bank!C$1:C4)` to count the new amount in `Report!B2` and `=SUM(Bank!C$1:C3)` to leave it out, and does not say that a closing balance leaves the payment out

#### Scenario: A payment below the last record

- **WHEN** a filter covers `A1:D5` on `Bank`, and the user inserts a row above row 6, or types a number in the empty row 6 of a filter column, or types `15 Dec` in `A6`, `Invoice` in `B6`, and then `500` or `=250+250` in `C6`
- **THEN** the status strip says that row 6 is outside the filter, says to clear the record in row 6 if it is already in the list, and if not, to insert a row above row 5, enter the record and any balance there, then clear it in row 6
- **AND** when the list takes no new record, it does not ask for a row. It says to keep the record in row 6, to change each total or link that needs it, and gives the reason. This applies to conditional formatting, data validation, a sort range in the filter or beside it, or other content that refuses row edits, to a protected worksheet, also when it allows row insertions, to a worksheet that hides its unused rows, and to a connected editor
- **AND** when row 5 is hidden, it asks for a row above the last record that the grid shows
- **AND** when merged cells join `A4:A5`, it asks for a row at the header of row 4, and when they join each shown record to the header row, it says to keep the record in row 6 and names the merged range
- **AND** in view mode, it says only that row 6 is outside the filter and that totals and links leave it out, and the steps come back in edit mode
- **AND** when the store refuses a row below the list because a total would leave it out, the refusal gives the same place for a record, or the reason why the list takes none and the steps that keep the record below the list. When the worksheet hides its unused rows, it asks to show them first
- **AND** a new selection with no change reads no row and no merged range for the notice
- **AND** the notice stays while row 6 holds data, and ends when an undo removes the amount or the row, or when the user closes it
- **AND** an insertion with no data at or below row 6 changes no part of the workbook and adds no undo step
- **AND** a later amount in row 6 does not bring back a notice that the user closed
- **AND** a new amount typed or pasted in row 7 after the close gives a notice for rows 6 to 7, undo ends that notice, redo shows it again, and no formula changes
- **AND** after the user closes the notice of an inserted empty row, the first amount in that row gives the notice again, and a later amount in the row does not
- **AND** a close or an amount on one worksheet keeps the notice and the closed rows of a list on another worksheet
- **AND** when the steps of a refused record show too, a close of one notice keeps the undo and redo of the other, and no undo or redo brings the closed one back

#### Scenario: Payments below the last record in a saved workbook

- **WHEN** a filter covers `A1:D5`, a saved workbook holds `500` in `C6`, and the user opens it, types `25` in `C7`, and pastes a payment in row 8
- **THEN** the open workbook gives no notice, the entry in row 7 gives one for rows 6 to 7, and the paste gives one for rows 6 to 8, also in a connected editor when each receipt applies
- **AND** an empty row, a heading, a note or a total of the list between the filter and the new amount gives no notice
- **AND** the editor reads only the rows from the new amount up to the first row that is no entry, and at most 1,000 rows

#### Scenario: A payment below a row that the user completes last

- **WHEN** a filter covers `A1:D5`, the user types `500` in `C6`, pastes a date and a name in row 7 and a complete payment in row 8, and then types `25` in `C7`
- **THEN** the status strip gives a notice for row 6 before the last entry, and for rows 6 to 8 after it, also when the user saves and opens the workbook before the last entry
- **AND** undo of the last entry brings back the notice of before, and redo gives rows 6 to 8 again
- **AND** when the user deletes the incomplete row 7 in place of the last entry, the notice names rows 6 to 7
- **AND** an empty row, a note, a heading or a total of the list below the new amount ends the rows of the notice
- **AND** the editor reads at most 1,000 entries below the new amount, and when it stops there, the notice says to look for more entries below its last row

#### Scenario: A total below the late payments

- **WHEN** a filter covers `A1:D5`, `C6` to `C8` hold `500`, `25` and `30`, and `C9` holds `=SUM(C6:C8)`, `=C6+C7+C8`, or `=Report!B2` while `Report!B2` holds `=SUM(Bank!C$1:C$5)`
- **THEN** the notice names rows 6 to 8, whether the user enters `C9` or `C7` last, also when the user saves and opens the workbook before the last entry
- **AND** after the user moves the named rows into the list, a total of the list counts each payment once
- **AND** when the notice named row 9 before the formula, because the row was inserted or held a date, it names rows 6 to 8 after it
- **AND** no label decides, and no formula is evaluated

#### Scenario: A formula that can be a total below the late payments

- **WHEN** a filter covers `A1:D5`, `C6` to `C8` hold payments, and `C9` holds `=SUM(C6:C8)*0.1`, `=C8`, or a formula with `INDIRECT`
- **THEN** the notice names rows 6 to 9, and says that row 9 can be a total and not to enter it in the list if it is one
- **AND** `=C6*0.2` or a link to a typed number in `C9` gives rows 6 to 9 with no such question
- **AND** a payment in `C8` beside the opening balance `=D7+C7` in `D8` gives none for row 8

#### Scenario: Entries below the last record that are no new payment

- **WHEN** a filter covers `A1:D5`, and the user types text, a number outside the filter columns, `=SUM(C2:C5)` or `=D5` in row 6, a number in the row of such a total, or a new number over an amount that row 6 held
- **THEN** the status strip gives no notice about row 6

#### Scenario: A balance of a group that starts inside the list

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A4` to `Report!A6` hold `=SUM(Bank!C$3:C3)` to `=SUM(Bank!C$3:C5)`, and a row is inserted above row 5 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A5`, and leaves the workbook unchanged

#### Scenario: Opening balances beside closing balances on another sheet

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A2` to `Report!A5` hold the opening balances `=SUM(Bank!C$1:C1)` to `=SUM(Bank!C$1:C4)`, `Report!B2` to `Report!B5` hold the closing balances `=SUM(Bank!C$1:C2)` to `=SUM(Bank!C$1:C5)`, and a row is inserted above row 5 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!B4`, and leaves the workbook unchanged
- **AND** when `Report!B4` is cleared, it refuses the insertion again and names `Report!A5`

#### Scenario: Opening and closing balances that take turns

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A2` to `Report!A7` hold `=SUM(Bank!C$2:C2)`, `=SUM(Bank!C$2:C3)`, `=SUM(Bank!C$2:C3)`, `=SUM(Bank!C$2:C4)`, `=SUM(Bank!C$2:C4)`, and `=SUM(Bank!C$2:C5)`, and a row is inserted above row 3 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A2`, and leaves the workbook unchanged

#### Scenario: A refusal that names a balance that is right

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!B2` to `Report!B5` hold `=SUM(Bank!C$1:C2)` to `=SUM(Bank!C$1:C5)`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end` and names `Report!B3`
- **AND** the message tells the user to enter the balance again with only the rows that belong in it, and to check the links to it. It does not say whether the new row belongs in it

#### Scenario: A filled balance on another sheet that starts before the first record

- **WHEN** a filter covers `A1:D5` on `Bank`, `Report!A2` to `Report!A6` hold `=SUM(Bank!C$1:C1)` to `=SUM(Bank!C$1:C5)`, and a row is inserted above row 4 of `Bank`
- **THEN** the store refuses the insertion with `filter-range-end`, names `Report!A4`, and leaves the workbook unchanged

#### Scenario: A new first record with a total less the newer records

- **WHEN** a filter covers `A1:D5`, `D2` holds `=SUM(C$1:C$5)`, `D3` to `D5` hold `=SUM(C$1:C$5)-C2` to `=SUM(C$1:C$5)-C2-C3-C4`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names `D3`, and leaves the workbook unchanged

#### Scenario: A row below the list that only a part of a balance includes

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C$1:C$5)-SUM(C3:C$6)` to `=SUM(C$1:C$5)-SUM(C6:C$6)`, and a row is inserted above row 6
- **THEN** the store refuses the insertion with `filter-range-end`, names `D2`, and leaves the workbook unchanged
- **AND** the same column with `=SUM(C$1:C$30)-SUM(C$1:C1)` to `=SUM(C$1:C$30)-SUM(C$1:C4)` takes the row, and each balance includes an amount in it

#### Scenario: A link to the latest balance with the newest record first

- **WHEN** a filter covers `A1:E5`, `E2` to `E5` hold `=SUM(C2:C$5)` to `=SUM(C5:C$5)` or `E2` to `E4` hold `=E3+C2` to `=E5+C4`, a cell of any sheet or a defined name refers to `E2`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names the cell or the defined name, and leaves the workbook unchanged

#### Scenario: A link to a latest balance that subtracts the newer records

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C$1:C$5)-SUM(C$1:C2)+C2` to `=SUM(C$1:C$5)-SUM(C$1:C5)+C5`, a cell of any sheet or a defined name refers to `D2`, and a row is inserted above row 2
- **THEN** the store refuses the insertion with `filter-record-chain`, names the cell or the defined name, and leaves the workbook unchanged

#### Scenario: A second record at the same row before its balance is filled in

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C$1:C2)` to `=SUM(C$1:C5)`, and two rows are inserted above row 4, one after the other
- **THEN** the store inserts both rows, and the balance of the last record includes both new amounts

#### Scenario: Two group totals with an empty cell between them

- **WHEN** a filter covers `A1:D5`, `F3` holds `=SUM(C2:C3)`, `F5` holds `=SUM(C2:C5)`, `F4` is empty, and a row is inserted above row 4
- **THEN** the store refuses the insertion with `filter-range-end` and names `F3`

#### Scenario: A record whose value comes from another sheet

- **WHEN** a filter covers `A1:D5`, column E is empty, `F2` to `F5` hold `=Report!C2` to `=Report!C5`, another cell refers to `F5`, and row 5 is deleted
- **THEN** the store refuses the deletion with `filter-record-used`, names the other cell, and leaves the workbook unchanged

#### Scenario: A range from the header row takes each new record

- **WHEN** a filter covers `A1:D5`, `D2` to `D5` hold `=SUM(C$1:C2)` to `=SUM(C$1:C5)`, and a row is inserted above row 2, 3, 4, or 5
- **THEN** the store inserts the row, and the balance of the last record includes the new amount

#### Scenario: A filter that the store cannot read whole

- **WHEN** the filter of a worksheet holds a sort state and a user inserts a row on that worksheet
- **THEN** the store refuses the insertion with `structure-blocked` and names the filter

#### Scenario: A reference to an empty row

- **WHEN** `C1` holds `=A900000`, no row 900000 exists in the file, and a row is inserted above row 2
- **THEN** `C1` holds `=A900001`, and no structure sized by the grid exists

### Requirement: Editing claims need save-verified fixtures

The support matrix SHALL list an editing command only when every fixture that its tests save has a save-verified record that matches the fixture hash and the serializer version (design D5a), and CI SHALL fail when a listed command does not meet this.

#### Scenario: A command with an unverified fixture

- **WHEN** the support matrix lists an editing command whose saved fixture has no matching save-verified record
- **THEN** CI fails and names the command and the fixture

### Requirement: Unreadable formula text

The editor SHALL refuse formula text that the reference tokenizer cannot read when a user enters it, and the store SHALL refuse every structural edit while the workbook holds such text from the file.

#### Scenario: A user enters an unreadable formula

- **WHEN** a user enters formula text that the tokenizer cannot read
- **THEN** the editor refuses the edit with a typed reason and the cell does not change

#### Scenario: An unreadable formula from the file

- **WHEN** the workbook holds a formula from the file that the tokenizer cannot read, and a user inserts a row
- **THEN** the store refuses the insertion, names the cell, and leaves the workbook unchanged

### Requirement: Ops carry intent

Editing ops SHALL name cells by sheet and reference and SHALL carry values, formula text, and format properties, never shared string or cell format indexes. The store SHALL resolve or append shared entries when it applies an op.

#### Scenario: Bold on a cell

- **WHEN** a user makes `B2` bold
- **THEN** the op carries the sheet, `B2`, and the bold property, and the store reuses or appends a cell format entry for it

### Requirement: View mode

The editor SHALL take a mode, `edit` or `view`, at creation and through `setMode`. In `view` mode it SHALL refuse every edit command with the typed reason `view-mode`, open no cell editor, and keep selection, sheet switching, zoom, and save available.

#### Scenario: An edit in view mode

- **WHEN** the editor is in `view` mode and a user types `7` into `B3`, or a host calls an editing command
- **THEN** no cell editor opens, the command returns the refusal `view-mode`, the workbook and the undo history do not change, and the reason is announced once

#### Scenario: The toolbar in view mode

- **WHEN** the editor is in `view` mode
- **THEN** every toolbar control that edits the workbook is disabled with the `viewMode` reason, and the save control keeps its own state

#### Scenario: Switching to view mode with an open edit

- **WHEN** a cell edit is open and the host sets the mode to `view`
- **THEN** the editor commits the open edit first, and then refuses later edits

#### Scenario: Switching to view mode with an edit the store refuses

- **WHEN** a cell edit with text that the store refuses is open and the host sets the mode to `view`
- **THEN** the editor refuses the switch and stays in `edit` mode, keeps the cell editor open with the typed text, does not change the workbook, and shows the refusal of the commit
- **AND** when the adapter's `mode` prop set the mode, the switch waits, the status strip shows that view mode waits for the cell edit, and the switch applies once the user commits or cancels the edit; a call to `setMode` on the editor instance during the wait ends the wait

#### Scenario: The mode prop of an adapter

- **WHEN** a host changes the `mode` prop of an adapter, and later calls `setMode` on the editor instance
- **THEN** the prop applies when it changes, and the instance call stays until the next change of the prop

#### Scenario: The mode before the editor mounts

- **WHEN** an adapter renders with `mode` set to `view` before the editor exists
- **THEN** the snapshot that the adapter reports has `mode` set to `view`

### Requirement: Sheet protection

When `x:sheetProtection/@sheet` of a worksheet is true, the store SHALL refuse with the typed reason `locked` a value edit on a locked cell, and each format or structural edit that the protection does not allow (ECMA-376 Part 1, 18.3.1.85). A cell SHALL be locked unless its cell format, or the cell style that it takes its protection from, unlocks it. The editor SHALL keep the protection element as the file holds it.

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

#### Scenario: Structural attributes

- **WHEN** a sheet is protected and a user inserts or deletes rows or columns
- **THEN** the store refuses each of the four commands with `locked` unless its attribute (`@insertRows`, `@deleteRows`, `@insertColumns`, or `@deleteColumns`) is false, and an allowed deletion deletes locked cells too

#### Scenario: The hash is kept and never checked

- **WHEN** a protected sheet with a password hash is edited where the protection allows it, and saved
- **THEN** the saved `x:sheetProtection` keeps its hash, salt, and spin count as the file held them, and the editor reads none of them

#### Scenario: The locked code

- **WHEN** the store refuses an op for the protection of its sheet
- **THEN** the refusal has the code `locked`, its message is in the shared strings, and a toolbar control that it locks shows a disabled reason by the same protection rule
- **AND** the refusal has `lock` set to the rule that refused it: `cell` for a locked cell that a value edit or a clear of values changes, `format` when the sheet does not allow formatting cells (a format, a clear of formats, or the formats part of a clear of values and formats), or `structure` for an insert or a delete that the sheet does not allow; the message names that rule and the command, so a clear of formats on unlocked cells never says that a cell is locked
