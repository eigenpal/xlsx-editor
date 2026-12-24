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
- **THEN** the key steps the active field's text history, including any steps for picked formula references
- **AND** the editor stays open and the key does not step the store history
- **AND** with no cell editor open, the same keys step the store history

#### Scenario: Undo and redo while picking a formula reference

- **WHEN** the user types `=SUM(` in a cell or the formula bar and drags from C2 to C6
- **THEN** the draft reads `=SUM(C2:C6` and the edit stays in its original cell
- **AND** one Undo restores the text and selection before the drag
- **AND** one Redo restores the final range
- **AND** the toolbar and the field's history keys use the same order for picks and subsequent typing
- **AND** new text ends the redo sequence
- **AND** these steps do not write a cell or step the store history

#### Scenario: Resize a formula reference from its outline

- **GIVEN** an open edit of a formula with a reference to cells of the shown sheet
- **WHEN** the user drags an edge or a corner of the outline of that reference with a mouse or a pen and no modifier key
- **THEN** only the row, the column or both that the edge moves change, and the opposite corner stays
- **AND** the `$` markers, the sheet name, the other terms and the caret stay
- **AND** the workbook does not change before the commit
- **AND** one Undo restores the reference, and Escape during the drag restores it and keeps the edit open
- **AND** the middle of each cell still takes a pick, and a press on an edge that does not move resizes nothing

#### Scenario: Pick a formula reference with the arrow keys

- **WHEN** the user types `=SUM(` in M18, in the cell or the formula bar, and presses the left arrow
- **THEN** the draft reads `=SUM(L18`, the grid outlines L18, and the edit stays open in M18
- **AND** the next arrow key moves the reference, and Shift with an arrow key moves the far corner of its range
- **AND** F4 changes the markers of the reference, and the next arrow keys keep them
- **AND** a key passes over hidden rows and columns, takes a merged range as one cell, and at an edge of the sheet keeps the draft
- **AND** a run of arrow keys is one Undo step of the draft, which restores the text and the caret before its first key
- **AND** the picked cell scrolls into view, and the argument hint does not cover it when there is another place

#### Scenario: Pick a reference when a frozen pane covers the cell

- **WHEN** frozen rows or columns leave no room for the edited cell at any scroll position
- **AND** the formula bar shows the draft with its caret after an opening parenthesis
- **THEN** an arrow key picks a reference, and Shift with an arrow key extends the range
- **AND** the headings stay in place and the keys leave the formula open
- **AND** one Undo step restores the draft before the first arrow key

#### Scenario: An arrow key that picks no reference

- **WHEN** the formula needs no operand at the caret, such as after a typed reference or the last `)`
- **THEN** the arrow key commits an edit that started by typing in the cell, and moves the caret in the formula bar, as with no formula
- **AND** a typed reference stays as it is
- **AND** an open suggestion list keeps the up and down arrows, and an input method keeps the keys that it composes
- **AND** in an edit of a stored formula, the arrow keys move the caret until the user presses F2 or types an operator, a comma, or an opening parenthesis, and F2 switches between the caret and the cells
- **AND** a place that a deletion or a paste left in a stored formula keeps the caret

#### Scenario: See and hear what the arrow keys do

- **WHEN** a formula is open in the cell or the formula bar, or a reference is selected in a stored formula that the formula bar shows
- **THEN** the formula bar shows whether an arrow key picks a cell, moves in the text, or finishes the edit, and what it does after F2, with no change to the grid or the focus
- **AND** the live region says the new use after F2, the reference of each pick once, and the reference that the draft has after an Undo, a Redo, or F4
- **AND** it drops a reference that the draft does not have any more
- **AND** with no open edit, neither the selection nor F2 opens one, and a cell that cannot be edited shows no such text

#### Scenario: Change matching references together

- **WHEN** the user selects `B2` in the open formula `=B2+B2*C2&"B2"`, presses Shift+F2 or Control+Shift+E, and picks C5
- **THEN** the draft reads `=C5+C5*C2&"B2"`, and one Undo restores the text and the selected reference
- **AND** a drag, an arrow key, and F4 change the same references, and no other cell or formula changes before or at the commit
- **AND** only references with the same form, corners, `$` markers, and sheet prefix match, and one that is a part of a longer reference, a name, or a text constant never does
- **AND** the formula bar and the live region say how many references change together, or why none do
- **AND** the first Escape restores the formula and the selection from before the first pick and keeps the edit open, and the next Escape cancels the edit
- **AND** typing or another caret position ends the change, and a pick without these keys changes only the selected reference
- **AND** more than 64 matches, or a result that is too long, change nothing

#### Scenario: Use the arrow keys in a formula with no function key

- **WHEN** a formula is open in the cell or the formula bar, and the user presses Control+E
- **THEN** the key does what F2 does there
- **AND** in the grid, in a value, and with Alt or Command, the browser and the page keep the key

#### Scenario: Correct a formula with the arrow keys

- **WHEN** the user picks L12 for `=SUM(` in M12, and Enter refuses the draft `=SUM(L12`
- **THEN** the up arrow moves the reference, Shift with an arrow key extends it, and typing goes on after it
- **AND** Control or Command with an arrow key moves the live reference to the edge of the data, and Shift extends it to there
- **AND** with a reference or one end of a range selected, F2 and an arrow key replace it, and the edit stays open in the same cell
- **AND** when that key picks the cell that the reference already names, it changes no text, opens no edit, and adds no Undo step, and the next arrow key moves or extends the reference from there

#### Scenario: Move the caret after a refused formula

- **WHEN** the user types `=ROUND(G5)` in the cell or the formula bar, Enter refuses it because the digits are missing, and the user presses Left
- **THEN** the caret moves before the `)`, no other commit runs, and the edit stays open with the same text and reason
- **AND** the arrow keys keep that use until the text changes, except where they pick a cell or move a pick, and F2 keeps its use
- **AND** after the user types `,2`, Enter or an arrow key in the cell commits `=ROUND(G5,2)`
- **AND** the same applies to each commit that is refused for the text of the formula, also before a save, and not to a refusal for another reason

#### Scenario: Extend a reference that the formula already has

- **GIVEN** D28 holds `=SUM(D5:D14)`, and its edit is open in the cell or the formula bar with the caret at any place of `D5:D14`, or with that whole reference selected
- **WHEN** the user presses D24 with Shift and then Enter
- **THEN** D28 stores `=SUM(D5:D24)`, and the press is one Undo step of the draft
- **AND** the first cell, its `$` markers and the sheet prefix stay as they are written, and the second end keeps its own markers, or takes those of a single cell, so `$D$5` becomes `$D$5:$D$24` and `D5:D14` with a press of D2 becomes `D5:D2`
- **AND** the next press, drag or arrow key with Shift goes on from the first cell, and a merged cell adds no more columns or rows
- **AND** with one end of the range selected, only that end moves
- **AND** a press with no key replaces the whole reference
- **AND** a reference to whole columns or rows, and Shift with another modifier key, keep the draft and report `formula-reference`

#### Scenario: Add a reference to a list of arguments

- **WHEN** the user types `=SUM(` in a cell or the formula bar, presses B2, and then presses B5 and C6 with the platform modifier (Control or Command)
- **THEN** the draft reads `=SUM(B2,B5,C6`, and each press is one Undo step of the draft
- **AND** a drag with the modifier changes only the argument that its press added, and Escape in the drag restores the text and the selection before the press
- **AND** the text after the reference stays, and the separator is a comma in every number locale
- **AND** a second press of a double-click on the same cell adds no second argument
- **AND** with the caret before the `)` of `=SUM(Revenue)`, where the workbook defines `Revenue`, of `=SUM(B2,100)`, or of `=SUM(B2*2)`, a press of B5 with the modifier adds `,B5` there

#### Scenario: Add a range after the closing parenthesis

- **GIVEN** the open edit of a cell or the formula bar holds `=SUM(B1:B2)` with the caret after the `)`
- **WHEN** the user drags from B4 to B6 with the platform modifier
- **THEN** the draft reads `=SUM(B1:B2,B4:B6)`, the caret stays after the `)`, the edit stays open, and no cell changes
- **AND** each more press with the modifier adds one argument before the `)`, one Undo removes it, one Redo puts it back, and Escape in the drag restores the text and the caret
- **AND** this applies only when the whole formula is one call that takes a list of arguments, and its last argument is complete
- **AND** in every other complete formula with a closing parenthesis, such as `=SUM(B2)*2`, `=ROUND(B2,0)`, `=(SUM(B2))` or `=SUM(B2,)`, and with selected text or the caret at another place outside the parentheses, the editor keeps the draft and reports `formula-reference`
- **AND** a press with no key or with Shift after the last `)`, with no live pick, commits the formula and acts on the grid

#### Scenario: Add a reference to a stored formula from the formula bar

- **GIVEN** no cell edit is open, the active cell holds `=SUM(Revenue)`, `=SUM(B2)`, `=SUM(B2,100)` or `=SUM(B2*2)`, and the formula bar has the keyboard with the caret before the `)`
- **WHEN** the user presses B5 with the platform modifier
- **THEN** the edit of the active cell opens with `,B5` added there, the formula bar keeps the keyboard, and the active cell and the selection do not change
- **AND** a drag, Undo, Redo and Escape in the drag act as in an edit that the user typed, no cell changes before the commit, and the commit is one undo step of the workbook
- **AND** a press with no key, with Shift, with Alt or with another combination of keys, and each press on a heading or the corner of the sheet, opens no edit and acts on the grid
- **AND** a press with the platform modifier opens no edit and acts on the grid where it cannot add an argument: outside a call, in a call that takes no list of arguments, inside a number, a name or a string, in an empty argument, and after a name that the workbook does not define
- **AND** with the caret after the last `)`, a press with the platform modifier adds the argument before that `)` as in an open edit, or opens no edit and reports `formula-reference` where the open edit does
- **AND** each press acts on the grid when the formula bar does not have the keyboard or is read-only, and when the active cell is locked
- **AND** a Control-click that opens the context menu opens no edit

#### Scenario: Replace a selected name or number with a reference

- **GIVEN** a cell editor or the formula bar holds `=SUM(Revenue,100)`, in an open edit or as the stored formula of the active cell, with exactly `Revenue` or `100` selected
- **WHEN** the user presses B5, or drags from B4 to B6
- **THEN** the reference replaces only the selected text (ECMA-376 Part 1, 18.17.2.1 and 18.17.2.5), the edit is open in its original cell, and one Undo restores the text and the selection
- **AND** where a reference cannot stand, such as in an array constant, the editor keeps the draft and the selection and reports `formula-reference`
- **AND** in an open edit the same applies with a part of a name or a number selected, or with text selected inside another constant
- **AND** when the active cell is locked, a press with no open edit acts on the grid

#### Scenario: A press that cannot add a reference to a formula

- **WHEN** the user presses a cell with the platform modifier where the call takes no list of arguments, or with Alt or another combination of modifier keys, and a press with no key would write a reference there, the caret of the open edit is inside parentheses, or the draft is a complete formula with a closing parenthesis
- **THEN** the editor keeps the draft, the caret, the active cell and the undo steps, and reports `formula-reference`
- **AND** the same applies to the platform modifier after a name that the workbook does not define, inside a number, a name or a string, after a space, and in a group
- **AND** the same applies to a press with a modifier key, Shift included, on a column heading, a row heading or the corner of the sheet: it adds no whole columns or rows
- **AND** the message tells the user to put the caret where a value is missing, and does not say that a press replaces a reference
- **AND** a press with no key there commits the formula and acts on the grid, and so does Shift with a press on a heading after the last `)`
- **AND** a Control-click that opens the context menu writes no reference

#### Scenario: A press with a modifier key after a refusal

- **WHEN** the commit of a formula is refused, and the user presses a cell or a heading with a modifier key while the caret is inside parentheses or after the last `)` of a complete formula, and no operand is missing there
- **THEN** the editor keeps the draft and the caret, gives the reason of the refused commit again, and does not try another commit
- **AND** after a refusal that is not about the formula, such as `go-to-reference`, a press with a modifier key inside parentheses adds an argument or reports `formula-reference`, as with no refusal
- **AND** after such a refusal, the first press after the last `)` adds nothing and reports `formula-reference`

#### Scenario: The grid moves under a press that a formula takes

- **GIVEN** a message that shows after a refused commit or a refused press, in a place where its room moves the grid
- **WHEN** the user drags from B10 straight to C10 to fill a missing operand, which clears the message
- **THEN** the draft holds `B10:C10`, the status strip keeps its height until the drag ends, and a small move inside the cell adds no row
- **AND** a double-click or a double tap on B10 writes `B10` once, as one Undo step, with or without the platform modifier, also when another cell is at that place at the second press
- **AND** a later press that the browser counts as a new one takes the cell that shows there
- **AND** where the message of a refused press covers the pressed cell, a repeated press leaves the keyboard in the formula

#### Scenario: A sheet tab while a formula waits for a reference

- **WHEN** a formula bar is mounted and the user presses the tab of another worksheet with a live pick, with the caret in an empty formula argument, or in an incomplete formula that takes a reference at the caret
- **THEN** the other worksheet shows, the edit stays open in its original cell, and the field keeps its text, caret and history
- **AND** the store does not change, and the snapshot names the sheet of the edit
- **AND** the tab of the sheet of the edit shows a mark, and the live region announces the shown sheet and the cell of the formula
- **AND** a complete formula commits before the other worksheet shows, unless it has a live pick, an empty argument at the caret, or a place that the next scenario names

#### Scenario: A sheet tab over a part of a formula that a pick can replace

- **WHEN** a formula bar is mounted and the user presses the tab of another worksheet with the caret on a reference, or with exactly one reference, name or number selected
- **THEN** the other worksheet shows, the edit stays open in its original cell, and the next press or drag there replaces that part only, with the sheet name before it and the `$` markers of a replaced reference
- **AND** for a selection in a stored formula in the formula bar, the edit opens first, unless the cell is locked or the editor is in view mode
- **AND** after a return to the sheet of the edit with its tab, a press replaces a reference to any sheet, and writes no sheet name
- **AND** with one end of a range selected, or with selected text of a constant or a name that takes no reference, a complete formula stays open on its sheet with `edit-pending`

#### Scenario: Type in a formula that shows another sheet

- **WHEN** a formula of `D4` on `Invoices` that started in the grid shows the sheet `Bob's costs`, and the user picks B2 and types `,rou`
- **THEN** the keyboard, the history and the composition stay in the cell editor, and the formula bar shows the draft, its caret or selected text, the reference colors and the function list
- **AND** the arrow keys and Tab take a function from the list, the shown sheet stays, and the user can pick more cells
- **AND** the formula bar shows `D4` in the name box and names the cell and the sheet of the edit, and so does the description of the field with the keyboard
- **AND** the same applies to a formula that started in the formula bar, which keeps its own caret
- **AND** no part of this covers a cell, and the marks and the names go when the sheet of the edit shows again
- **AND** a scroll on the sheet of the edit does not move the text or the list to the formula bar

#### Scenario: A range of another sheet in a formula

- **WHEN** the user types `=SUM(` in `A1` of `Data`, presses the tab `Bob's costs`, drags from B2 to B9, types `)` and presses Enter
- **THEN** the draft reads `=SUM('Bob''s costs'!B2:B9)`, with the sheet name before the first cell only (ECMA-376 Part 1, 18.17.2.3)
- **AND** `Data` shows again, and one transaction writes the formula to its `A1`
- **AND** a pick after a return to `Data` with its tab writes a reference with no sheet name
- **AND** the grid outlines only the references to the shown worksheet

#### Scenario: Inspect a stored formula

- **WHEN** no edit is open, the keyboard is not in the formula bar, and the user selects the one cell `F4` with `=SUM(D2:D3)`
- **THEN** the formula bar marks `D2:D3` and the grid outlines those cells in the same color, under the selection and the dashes of a pending copy
- **AND** a pointer over the reference in the formula bar emphasizes its outline, and the selection, the text, the history and the store do not change
- **AND** the same applies in view mode, on a protected sheet and in a connected workbook, and sends no message
- **AND** a selection of more than one cell, a reference to another worksheet, and a cell whose format hides its content on a protected sheet (`@hidden`, ECMA-376 Part 1, 18.8.33) show no mark

#### Scenario: Cancel a formula that shows another sheet

- **WHEN** the user presses Escape while a formula of `Data` shows another worksheet
- **THEN** `Data` shows again with its selection and scroll position, the cell keeps its content, and the store does not change

#### Scenario: Other commands while a formula shows another sheet

- **WHEN** a formula shows another worksheet and a save, a paste, a sheet edit, or another command that commits the open edit runs
- **THEN** the command is refused with `edit-pending`, and the draft and both sheets do not change
- **AND** a press on a cell that adds no reference is refused in the same way
- **AND** the message says that a cell edit is still open, and tells the user to press Enter to finish it or Escape to cancel it, then to try again; the message of a save says that the workbook was not saved
- **AND** after a refused press on a cell or a heading, also a secondary press, the field that had the keyboard last has it again, with its caret, also when the user left it for a field of the page
- **AND** after any other refused command, that field takes the keyboard from the grid or from no element, and never from a field or a button of the page
- **AND** when a tab shows a sheet after a refused save, the message goes, and so do the invalid mark and the reason of the cell editor
- **AND** Enter on an incomplete formula shows the sheet of the edit, with the draft open and the reason of the formula
- **AND** a commit that the store refuses keeps the draft open on the sheet of the edit, with the reason

#### Scenario: The workbook changes while a formula shows another sheet

- **WHEN** another writer adds, moves or renames a sheet
- **THEN** the edit stays with its own worksheet part, and a formula with a lost sheet name is refused at the commit
- **AND** when the worksheet of the edit goes, the editor drops the edit with `edit-dropped` and writes nothing

#### Scenario: A sheet that a pick cannot name

- **WHEN** the user presses a tab during a formula that waits for a reference, and no formula bar is mounted, the sheet name is not unique (ECMA-376 Part 1, 18.2.19), or the live pick is the second end of a typed range such as `B2:`
- **THEN** the editor keeps the original sheet, field, text and selection
- **AND** it reports `edit-pending` for a live pick or an empty argument at the caret, and the refusal of the commit for any other incomplete formula, such as `unreadable-formula` for `=SUM(`
- **AND** the user can press Enter to commit a valid formula or Escape to cancel the edit

#### Scenario: A function and a worksheet with the same name

- **GIVEN** the workbook has a visible worksheet `Index`, and no table or defined name `Index`
- **WHEN** the user types `=INDEX` in a cell or the formula bar and presses Tab or Enter
- **THEN** the draft reads `=INDEX(`, the argument hint shows, one Undo restores `=INDEX`, and no cell changes
- **AND** the worksheet is the next row of the list, and Down and then Tab or Enter write `=Index!`
- **AND** after an apostrophe or before a `!`, only the worksheet is offered (ECMA-376 Part 1, 18.17.2.3), and a name with its `(` stays a call (18.17.2.4)
- **AND** a complete defined name comes before both, and Tab or Enter commits it as typed

#### Scenario: Offer the numbers above a blank cell

- **GIVEN** an empty B5 below three visible numeric inputs of the same style in B2:B4
- **WHEN** a user types `=SUM(`, `=AVERAGE(`, `=MIN(`, `=MAX(` or `=COUNT(` in B5 or in its formula bar
- **THEN** the editor MAY suggest B2:B4 (ECMA-376 Part 1, 18.17.2.3) as an argument of SUM (18.17.7.306), AVERAGE (18.17.7.18), MIN (18.17.7.212), MAX (18.17.7.205) or COUNT (18.17.7.52)
- **AND** the editor MUST omit the offer when the destination uses a date, time, percentage or text format. It checks the format that an edit would use, including row and column formats.
- **AND** the offer shows the address, the number of inputs and a dashed outline before a choice
- **AND** a press on the offer or Tab inserts the range and the closing parenthesis in one draft step. It commits no change.
- **AND** a manual pick takes priority. The editor never proposes a partial run at the work limit, cells across hidden rows or a range inferred from adjacent columns.

#### Scenario: Reach later functions from a short prefix

- **WHEN** the user types `=s` and moves down past the first eight choices
- **THEN** the list scrolls to the active choice without scrolling the grid
- **AND** the first choices keep their order, including worksheet names
- **AND** Tab on `SEARCH` writes `=SEARCH(` in the field, and Undo restores `=s` without a workbook edit
#### Scenario: A typed name that looks like an error for a function

- **WHEN** the user types `=AVERGE`, `=VLOKUP`, `=SUMM` or `=conut` in a cell or the formula bar, also inside another call, and no offered function starts with that name
- **THEN** the list shows the predefined functions that differ by one doubled, extra, missing, wrong or swapped letter (ECMA-376 Part 1, 18.17.2.4 and 18.17.7), in a group whose visible name says that they are suggestions and how to choose one
- **AND** `=total` and `=add` suggest `SUM`, which adds its arguments (Part 1, 18.17.7.306)
- **AND** no suggested row is active, so Tab and Enter keep the name as typed, until Down or Up makes a row active or the user presses a row
- **AND** the live region announces the suggestions, one Undo restores the typed name after a choice, and Escape closes the list and keeps the draft
- **AND** a worksheet or defined name that starts with the typed text comes first, and a name that the workbook holds in any scope (Part 1, 18.17.2.5), a string, a reference and a known function outside the catalog get no suggestion

#### Scenario: Leave a cell with an incomplete function name

- **WHEN** the user types `=su` in a cell or the formula bar, the workbook has no name `su`, and the user then presses Shift+Tab or Shift+Enter, presses another cell or a sheet tab, or saves
- **THEN** the editor stores nothing, keeps the draft, the caret, the active cell and the keyboard in the field, and reports `unfinished-name` with `su` as the subject
- **AND** the Left and Right arrow keys do the same in a cell edit that started by typing, where they commit
- **AND** the field is marked invalid, its description gives the reason, and the live region announces it; a refused save says that the workbook was not saved
- **AND** the list of functions stays, Tab or Enter completes the highlighted name, and the next change of the text clears the reason
- **AND** the same applies after Escape closes the list, after an Undo of the completion, after a move of the caret, and to `=SUM`, `=B2*rat`, `=SUM(B2,su` and `=su` before a space
- **AND** Escape with the list closed cancels the edit, and the next save runs
- **AND** when the surface closes, the cell keeps its stored content and the snapshot has the refusal

#### Scenario: A name that the editor does not refuse as incomplete

- **WHEN** the last typed name is a table or a defined name of the workbook (`x:definedName`, `CT_DefinedName`, ECMA-376 Part 1, 18.2.5), in any letter case, also a hidden name, a constant, a name of one sheet, or a name inside `mc:AlternateContent`
- **THEN** the commit stores the formula as typed
- **AND** so it does for a name that starts no offered function, a name that the stored formula already had, a name with more of the formula typed after it such as `=Rate*2`, and a pasted formula, because a name with no definition is valid formula text (Part 1, 18.17.2.5)
- **AND** `enterValue` and the store never report `unfinished-name`

#### Scenario: Leave a cell with a call that misses an argument

- **WHEN** the user types `=ROUND(F20)` in a cell or the formula bar and commits the edit or saves, and ROUND needs `number-digits` too (ECMA-376 Part 1, 18.17.7.278)
- **THEN** the editor stores nothing, keeps the draft, and reports `formula-syntax` with a message that names the argument and shows the call in the words of the argument hint, `digits` and `ROUND(number, digits)`
- **AND** `missingArgument` in the refusal keeps the names of the standard, `number-digits` and `ROUND(x, number-digits)`, for the host
- **AND** `=ROUND(F20` gets the same help with the advice to add the closing parenthesis
- **AND** `=SUM()` and `=IF()` are refused in the same way, because they have no argument-list (Part 1, 18.17.2.4)
- **AND** an empty argument after a comma, as in `=ROUND(F20,)`, a missing option, a function with no argument help, and a defined name with the text of the function all commit as typed
- **AND** the draft can have as many such calls of each function as the stored formula has, in any order and with other operands: `=ROUND(F20)` can change to `=ROUND(F21)*2`, but not to `=ROUND(F20)+ROUND(F21)`
- **AND** when the user deletes the last `)` of a stored `=ROUND(F20)`, the message asks only for the closing parenthesis
- **AND** `enterValue`, a paste in the grid, and the store have no such check

#### Scenario: Add the missing closing parentheses after a refused commit

- **WHEN** a commit or a save refuses a formula such as `=AVERAGEIF(C5:C12,"Kitchen",G5:G12` only because the `)` characters at its end are missing (ECMA-376 Part 1, 18.17.2 and 18.17.2.4)
- **THEN** the editor offers to add them, beside the cell or below the formula bar field, and changes nothing before the user takes the offer
- **AND** Ctrl+Enter, Cmd+Enter, or a press on the offer writes them in both fields as one undo step, with the caret at the end, and the edit stays open with nothing stored or evaluated
- **AND** Escape or a press on the cross hides the offer and keeps the draft, a change of the text removes it, and the next refused commit shows it again
- **AND** a held key takes no offer, and the repeats of the key that took or hid one do not commit or cancel the edit
- **AND** nested calls get all their `)` characters, as in `=IF(B2>0,ROUND(SUM(B1:B3),1`
- **AND** there is no offer when another place for them gives a formula that the editor accepts, as in `=SUM(B1+C1` or `=IF(B1>0,SUM(B1,C1`
- **AND** there is no offer for a missing or empty argument, a wrong number of arguments, a function with no argument help, a parenthesis inside a string-constant after the open one, or a formula that stays unreadable
- **AND** the search for another place has a fixed limit, and past it there is no offer

#### Scenario: A new sheet or a rename while a formula waits for a reference

- **WHEN** a formula has a live pick, has the caret in an empty argument, or shows another worksheet, and the user double-clicks the tab of the shown sheet or presses the add button
- **THEN** no rename starts, no sheet is added, and the editor reports `edit-pending`
- **AND** the draft, its caret, the shown sheet and the store do not change

#### Scenario: An added argument from another sheet

- **WHEN** the user picks `B2` in `=SUM(` on `Data`, presses the tab `Bob's costs`, and presses `B4` with the platform modifier
- **THEN** the draft reads `=SUM(B2,'Bob''s costs'!B4`, and one Undo removes only the added argument
- **AND** the same press adds the argument after a whole argument of another kind, such as a name that the workbook defines or `B2*2`
- **AND** where the call takes no list of arguments, or on a heading or the corner of the shown sheet, the press reports `formula-reference` and keeps the draft and the shown sheet

#### Scenario: Names in a formula that shows another sheet

- **WHEN** a formula of `Data` shows another worksheet and the user types a defined name
- **THEN** the list offers the names in scope for `Data` (`x:definedName/@localSheetId`, ECMA-376 Part 1, 18.2.5), not those of the shown sheet, and says that a name with that scope is on the sheet of the formula
- **AND** Enter on a complete name that the list omits, such as a hidden name, commits it as typed

#### Scenario: A sheet tab after a refused formula

- **WHEN** a commit refused the formula, its text and caret did not change, and the user presses the tab of another worksheet
- **THEN** the other worksheet shows only when the caret is at an empty place for a reference
- **AND** otherwise the sheet, the draft and the reason stay, so no press replaces a reference of the refused formula

#### Scenario: Toolbar undo with an open cell edit without a formula history step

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

#### Scenario: A correction for a refused formula

- **WHEN** the commit of an open edit refuses `=SUMM(L11:L12)` or `=SUM(L11;L12)`, in the cell or the formula bar
- **THEN** the message suggests `SUM` for the first and a comma between arguments for the second (ECMA-376 Part 1, 18.17.2.4 and 18.17.7), and the draft, the cell and the history do not change
- **AND** the suggestion shows only when that one change makes the formula acceptable, for the one predefined function that the list of an open formula also suggests, such as `AVERAGE` for `AVERGE` and `SUM` for `TOTAL`, or for semicolons directly inside calls with no comma in the formula
- **AND** a name that the workbook holds, another function such as `IFS`, an array constant and a reference to another workbook keep the general message

#### Scenario: A character that can only be in quoted text

- **WHEN** a user commits `=D5×E5`, `=D5÷2` or `=“Kitchen”`, in the cell or the formula bar, or a paste or a command writes such text
- **THEN** the store refuses it with `unreadable-formula`, because the character is not an operator (ECMA-376 Part 1, 18.17.2.2), part of a name (18.17.2.5) or a quotation mark of text (18.17.2.1), and the cell and the history do not change
- **AND** a refused commit keeps the draft and its message names the character, with `*`, `/` or `"` to use in its place, or the position of a character that does not show
- **AND** quoted text, letters of all scripts, and a sheet, a table or a defined name that the workbook holds are accepted with any character
- **AND** a formula of the file with such a character keeps its text through other edits and a save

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

#### Scenario: Hidden content

- **WHEN** a sheet is protected and a user selects a cell with content whose cell format, or the cell style that it takes its protection from, sets `x:protection/@hidden` to true (ECMA-376 Part 1, 18.8.33)
- **THEN** the grid shows the value, and the snapshot, the formula bar, the cell editor, and the live region give no content of the cell, whether it is a formula, a text, or a number
- **AND** the snapshot states that the content is hidden, and the formula bar shows a note, so the cell does not look empty

#### Scenario: An entry over hidden content

- **WHEN** a user opens an edit of an unlocked cell with hidden content
- **THEN** the edit opens blank, a commit of a blank edit keeps the cell and adds no undo step, and a commit of typed text replaces the content, which is then hidden
- **AND** a clear of values empties the cell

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
