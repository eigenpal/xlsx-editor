# Edit cells

This guide describes cell edits, typed values, the formula bar, the name box, and saves. For setup, see the [package README](../README.md).

## Edit a cell

To edit a cell, select it and type, press F2, or double-click it. Press Enter to commit the edit. Text that starts with `=` is a formula in A1 notation. The editor stores a formula (`x:f`) without a cached result (`x:v`), and sets `x:calcPr/@fullCalcOnLoad` to ask the next consumer to recalculate the workbook. If the editor cannot store an edit, it keeps your text and shows the reason.

A typed formula can call only the predefined functions of ECMA-376 Part 1, 18.17.7, in any letter case. A call to another function, such as a future function or a name with a stored-name prefix, is refused with the reason `unsupported-function`. A defined name, a table reference, or a sheet name is not a call. A formula that the workbook holds keeps its stored text, and the formula bar, the cell editor, and the announcement show it as stored, prefixes included. A save writes it unchanged. A commit of an edit to such a formula is refused with `unsupported-function`, because the text calls a prefixed name; cancel the edit to keep the stored formula.

### Add a range to a formula

To total the amounts in C2 through C6, select C7. Start in the cell or in the formula bar.

1. Type `=SU`. When the list highlights `SUM`, press Tab or Enter to insert `SUM(`.
2. Move the pointer over C2. Check the outline, then drag from C2 to C6.
3. Check that the draft reads `=SUM(C2:C6`. The active cell must still be C7.
4. Type `)` and press Enter. Undo restores the previous content of C7.

To change the range, select `C2:C6` in the formula bar and drag over the new range.
Check that the closing parenthesis stays in place. Press F4 to cycle through absolute and relative references.
During the edit, Undo restores the text and selection from before a pick or drag.
Use Redo to put the reference back. A full drag takes one step.
If you type a comma after a pick, toolbar Undo first removes the comma.
The next Undo removes the reference. Neither step changes the saved cell.

#### Pick cells with the arrow keys

You can build the same formula without a mouse. For example, to total L16 through L18 in M18:

1. Select M18 and type `=SUM(`. Start in the cell or in the formula bar.
2. Press Left arrow. The draft reads `=SUM(L18`, and the grid outlines L18.
3. Hold Shift and press Up arrow twice. The draft reads `=SUM(L16:L18`.
4. Type `)` and press Enter.

An arrow key picks a cell where the formula needs a value: after `=`, `(`, a comma, or an operator. It never replaces a reference that you typed, unless you select that reference.
The next arrow key moves the picked reference. With Shift, it moves the far corner of the range. The keys pass over hidden rows and columns, and treat a merged range as one cell.
To go to the edge of the data, hold Control or Command with the arrow key after a pick. Add Shift to extend the range to that edge.
Press F4 to pin the reference. The next arrow keys keep the `$` markers.
Type to continue the formula. After that, an arrow key can pick the next argument.
One Undo removes a whole run of arrow keys. F4 is a step of its own.
If Enter refuses the formula, the pick stays active. Press an arrow key to change the reference, or type the missing part.

To move the caret with the arrow keys, press F2. Press F2 again to pick cells.
If your keyboard uses the function keys for something else, press Control+E in the open formula. It does the same as F2.
When you edit a stored formula, the arrow keys start with the caret. After you type an operator, a comma, or `(`, the next arrow key picks a cell.
For example, select a cell that holds `=D14*E14`, press F2, type `+`, and press Up arrow. The draft adds the cell above.
To move the caret from there, press F2 twice, or press Home or End.
In the formula bar, the first arrow key picks a cell only where you typed last, or where you press F2.

The end of the formula bar shows what the arrow keys do at the caret, and what they do after F2. For example, it shows "Arrow keys pick cells. F2: move in text". In a cell, "Arrow keys finish the edit" means that an arrow key commits the edit and moves to the next cell.
In an editor less than 1100 pixels wide, the text is shorter and has two lines, such as "Arrows: pick" and "F2: move in text". Below 640 pixels, only the answer about matching references shows.

To replace a reference without a mouse, select it in the formula and press F2. The first arrow key writes the cell beside the edited cell over it, and the edit stays open.
Select one end of a range to replace only that end.
You can also select the reference in the formula bar before you change the formula. The end of the bar then shows "F2: pick cells". Neither the selection nor F2 starts an edit. The first arrow key that picks another cell does.
If the first arrow key picks the cell that the reference already names, the formula stays the same. Press the arrow key again to go on from that cell, or hold Shift to select a range from it.

#### Change matching references together

A formula such as `=B2*C2+B2` can name one cell several times.
To change these references together, select one of them and press Shift+F2 or Control+Shift+E. The end of the formula bar shows how many matches change together.
Then pick a cell or a range with an arrow key, a click or a drag. F4 changes all of the matches too.
When the formula bar shows "F2: pick cells", press F2 or Control+E before the arrow key.

References match when they have the same cells, the same `$` markers and the same sheet name. `B2` does not match `$B$2`, `B20`, `Costs!B2` or the text `"B2"`.
The change is only in the formula that you edit. If more than 64 references match, the editor selects none and tells you why.

Each pick is one Undo step. Press Escape to put back the formula from before the first pick. The edit stays open.
Type, or move the caret, to continue with only the text that you selected. Without these keys, a pick always changes only the selected reference.

#### Add and change references

To add a separate cell or range, hold Control and click or drag. Use Command if your keyboard has that key.
For example, type `=SUM(`, press B2, then hold the key and press B5 and C6. The draft reads `=SUM(B2,B5,C6`.
Each press adds one argument, and Undo removes it. This works in functions that take a list of arguments, such as `SUM`, `AVERAGE`, `COUNT`, `MIN`, and `MAX`.
If you already typed the closing parenthesis, keep the caret after it and use the same key.
For example, `=SUM(B2)` becomes `=SUM(B2,B5)`. This works when the whole formula is one such function.
In a longer formula, such as `=SUM(B2)*2`, first put the caret after the argument inside the parentheses.
During an edit, in another place, or with another modifier key, the editor keeps the draft and says why. Type a comma or an operator, then press the cell.

To add an argument to a stored formula, select its cell. In the formula bar, put the caret after a complete argument, for example before the `)` of `=SUM(Revenue)`.
Hold the same key and press B5. The edit starts, and the draft reads `=SUM(Revenue,B5)`. Press Enter to commit it, or Escape to cancel it.
Before an edit starts, a press with no key moves the active cell. Where the press cannot add an argument, the key adds the cell to the selection. The formula does not change.

To change only one end, select just its address. Drag to the cell that should replace that address.
For example, select `C6` in `C2:C6` and drag to C9. The range becomes `C2:C9`.
To replace a name or a number, select it and press the cell. For example, select `Revenue` in `=SUM(Revenue)` and press B5. The draft reads `=SUM(B5)`.
To replace a function, select its name and type a new one. The list keeps the existing arguments.
Use the Up and Down arrows to highlight a name. The list scrolls as you move.
For example, type `=s` and move past the first choices to reach `SEARCH`. Press Tab to insert it.
If a name looks like an error, such as `=AVERGE`, the list suggests a function below "Did you mean?". Press Down to highlight it, then Enter. Without that choice, the editor keeps the name as you typed it.
Press Escape to dismiss the list. A second Escape cancels the edit.
If you leave the cell with an incomplete function name, such as `=su`, the editor keeps your draft and says why. This applies to the arrow keys, a press on another cell, a sheet tab, and a save.
Choose a function from the list, or finish its name and type `(`. A defined name commits as you typed it, also when the list omits it.
The editor marks the matching parentheses beside the caret. Check any mark that has no partner.
When the editor can identify a missing or extra closing parenthesis, it gives a correction.
If only closing parentheses are missing at the end, as in `=ROUND(G5,2`, a suggestion shows the result.
Press Control+Enter or Command+Enter, or press the suggestion, to add them. Then press Enter to apply the formula.
Press Escape to hide the suggestion and continue to type. No suggestion appears when the parentheses can go in more than one place.
It can also identify a missing double quote around text.
For `=AVERGE(L11:L12)`, it suggests `AVERAGE`. For `=TOTAL(L11:L12)`, it suggests `SUM`. For `=SUM(L11;L12)`, it tells you to put a comma between arguments.
For `=COUNTIF(D5:D24,>0)`, it tells you to put the condition in double quotes, as in `">0"`.
Your text stays in the editor. Correct the formula and press Enter to try again.

A word that the workbook does not define does not stop the formula, because you can define the name later. After you press Enter, the status strip names the cell and the word, and shows how to correct it:

- `=SUMIF(C5:C24,Kitchen,D5:D24)` needs double quotes around the text: `"Kitchen"`.
- `=D5xE5` needs an asterisk: `=D5*E5`.
- `=D5 kg` needs `&` and double quotes: `=D5&" kg"`.

The notice ends with the next change. A pasted formula, a word that the formula had before the edit, and a name of another sheet give no notice.

The outlines and argument hints describe the draft. They do not calculate the formula.

#### Read the help of a function

While you type a formula, the popup beside it tells what the active function does and shows an example. The help is the same in the cell and in the formula bar.

1. Type `=SUM` and press Down arrow. The popup describes `SUMIF` and shows `=SUMIF(B2:B20,"Travel",D2:D20)`, the total travel cost.
2. Press Tab to insert `SUMIF(`. The popup marks `range` in the signature and in the example, and tells what to write there.
3. Pick a range. The popup gets smaller while you pick, and it leaves the picked cells in view.
4. Type a comma. The help goes on to the condition.

To hide the help, press F1 or select **F1: hide help**. The list and the signature stay. To show the help again, press F1 while a list or a signature shows.
The editor keeps your choice until you close it. In a short window, the description can appear beside the list below the formula bar.
When there is less space, the popup first leaves out the example, then the description.

The list gives a description and an example for each function. If a translation omits a description, you still get help for the current argument.
An example is a fixed text. It does not read your workbook, and nothing calculates it.

You can also choose a defined name for a cell or range. The list shows where each name applies.
Move the pointer over a reference in the formula to find its outline in the grid.

If frozen rows or columns leave no room for the edited cell, use the formula bar.
It shows the caret and the function list. You can keep typing without moving focus.

### Check the cells of a finished formula

Select the cell of a formula. Each reference has the same color in the formula bar and in the grid.
For example, select F4 with `=SUM(D2:D3)`. The formula bar marks `D2:D3`, and the grid outlines D2 through D3.
Move the pointer over a reference in the formula bar to emphasize its outline. This starts no edit and keeps the selection.

The colors show in view mode and on a protected sheet too. They do not show in these cases:

- More than one cell is selected. A merged cell counts as one cell.
- The reference names another sheet or another workbook. Rows and columns that are hidden have no outline.
- The sheet is protected and the cell format hides the content (`x:protection/@hidden`, ECMA-376 Part 1, 18.8.33). The formula bar then does not show the formula. See [Hidden content](view-mode-and-protection.md#hidden-content).

### Use cells from another sheet

To total the amounts in B2 through B9 of the sheet `Unit costs`, start in the cell for the total.

1. Type `=SUM(`.
2. Click the tab **Unit costs**. The formula stays open in the formula bar. A line marks the tab of its sheet. The formula bar names the cell of the formula, for example **Editing D4 on Invoices**.
3. Drag from B2 to B9. Check that the formula bar reads `=SUM('Unit costs'!B2:B9`.
4. Type `)` and press Enter. The editor shows the first sheet again and stores the formula in its cell.

The editor adds the sheet name, and quotation marks when necessary. Only references to the shown sheet have an outline.
You can keep typing when you started the formula in the grid. The formula bar shows the text, the insertion point, the colors of the references, and the function list. Use the Up and Down arrows and Tab in the list, then pick more cells.
To add a cell of the first sheet, click its tab. The formula stays open there.
To keep the last range and add one more, hold Control or Command and press the cell, on any of these sheets.
To cancel the formula, press Escape. The first sheet shows again, with its cell and selection as before.

A tab keeps the formula open while the formula waits for a reference, such as after a pick or in an empty argument.
To replace a part of the formula, select a reference, a name, or a number, then click the tab and press the cell. The caret in a reference is enough during an edit.
At any other place, a tab commits a complete formula, then shows the other sheet.

These limits apply:

- The formula bar must be on the page. Without it, the tab keeps the sheet and shows the reason.
- While another sheet shows, a save, the other edits, and a press that adds no reference are refused. The formula stays open, and the message gives the keys. Press Enter to finish the formula or Escape to cancel it, then try again. If the formula is not complete, Enter shows the first sheet with the formula and the reason.
- While the formula waits for a reference or shows another sheet, the rename of a sheet with a double-click and **Add a sheet** wait too.
- A pick on another sheet replaces a whole range, not only one end of it. With one end selected, the tab keeps the sheet.
- A pick does not write a reference to a range of sheets or to another workbook.

You can also type the start of a sheet name. Select the sheet in the list and press Tab. Then type the address, for example `B3`.
The result is a reference such as `'Unit costs'!B3`.

## Typed values

Typed text in a number form stores a number: a percent (`12%`), a currency amount (`$5.50`), a grouped number (`1,234.5`), a negative in parentheses (`(100)`), a fraction with a whole part (`1 1/2`), a date (`2026-11-12`), a time (`13:45`), an elapsed time (`36:00`), or a date and a time (`2026-11-12 13:45`). A date or a time stores its serial number in the date system of the workbook (`x:workbookPr/@date1904`, ECMA-376 Part 1, 18.17.4.1). The `numberLocale` prop sets the separators. A date with no year, such as `3/15`, takes the current year of the host clock. A cell with the General format also takes the number format of the form, in the same undo step. A cell with another number format keeps it. A cell with the Text format keeps your text, but a formula stays a formula.

### Day and month order

An ISO 8601 date such as `2026-12-05` reads the same in every cell. So does `2026/12/05`: a date with a four-digit year first is always year, month, day, also in a `yyyy/dd/mm` cell. For a date such as `05/12/2026`, the editor uses the first of these orders:

1. The custom number format of the cell. In a `dd/mm/yyyy` cell, `05/12/2026` is 5 December 2026. In an `mm/dd/yyyy` cell, it is 12 May 2026.
2. The short date of the `numberLocale` prop, which is built-in format 14. The default is US English, with the month first.

A number format has an order when it shows the day and the month as numbers, once each. Text in quotes does not change this, so `"Due "dd/mm` has an order. In a format with no year, a letter outside quotes gives none, because it can be the year of another calendar. So `d日m月` has no order and uses the number locale, but `d"日"m"月"` has the day first. A format such as `e/m/d`, with a year of another calendar, has none. A format with a month name, such as `d-mmm-yy`, has none. A format with the year first, such as `yyyy-mm-dd`, does not order `05/12/2026`. A cell with a built-in date format uses the order of the number locale, because the language of the application can change those formats.

A time with one `:` is always hours and minutes, also in an `mm:ss` cell. There, `05:30` stores 5 hours 30 minutes, and the cell shows `30:00`. For 5 minutes 30 seconds, type `0:05:30`.

The editor never selects an order from the numbers. A date that is not valid in its order, such as `12/30/2026` in a `dd/mm/yyyy` cell, stays text, and the status strip [names the cell](#text-that-looks-like-a-number-or-a-date). A `.` separates a date only when the cell format or the short date uses `.`, and the date reads in the order of the one that does. So with a `dd.mm.yyyy` short date, `05.12.2026` in an `mm/dd/yyyy` cell is 5 December 2026, but `05/12/2026` is 12 May 2026. A paste of plain text reads each value in the order of the cell that receives it.

### Exceptions

On a sheet whose protection does not allow formatting cells, or in a workbook whose list of cell formats or number formats is full, or whose styles part the editor cannot read, the cell keeps its format and stores the number. So does a code of the number locale that the editor cannot read. To keep any entry as text, start it with an apostrophe (`'007`). In a date cell (`x:c/@t="d"`), ISO 8601 text such as `2024-03-01` stays a date.

### Text that looks like a number or a date

The editor never guesses the meaning of a form that it does not read with the number locale and the date order of the cell. With US English rules, `1,2` and `1.166,67` stay text, and so do `2026-02-31` and `30 Nov 2026`. Functions such as `SUM` can leave such text out of a total. When you type or paste such text in a field of numbers or dates, the status strip names the cell and shows a form that the editor reads. The other cells of the paste keep their values.

- A field of numbers or dates is a cell with a number, date, or time format. A cell with the General format also counts when the cell above it, or above the pasted block, holds a number.
- To correct the cell, enter the value again in the form that the notice shows. An ISO 8601 date, such as `2026-12-31`, and a time, such as `18:30`, read in each locale. The form fits the number format of the cell: `18.30` in an `h:mm` cell asks for a time.
- To keep the text, enter it with an apostrophe at its start (`'1,2`). The notice then ends for that cell, and an undo of another edit does not bring it back.
- To keep a range as text, apply the Text format to it. The notice then ends for its cells. When you undo the format, the notice comes back.
- The notice stays until you correct or clear each such cell of the sheet, or undo the entry. It counts the cells that still need a check, for at most 1,000 cells. After a larger paste, check the rest of the range too. When you undo a correction, the text and its notice come back, and a redo ends the notice again.
- When the same paste also leaves data below a table, the strip shows both notices. The notice of the table comes first and ends at the next change. The notice of the text is then short: it names the cell and the problem, and counts the other cells.
- When the value also replaces a formula in a calculated column of a table, the notice of the formula comes before the notice of the text in the same way.
- In a connected editor, the notice comes when the host confirms the entry.
- A label such as `N/A` or `12 kg`, and a cell with the Text format, give no notice. Text that the file already holds gives none either.

A form that your locale reads is stored with no notice, also when its author meant another value: with US English rules, `1,234` is one thousand two hundred thirty-four. Set `numberLocale` to the locale of your users.

When you edit the cell again, the cell editor shows a date as ISO 8601, a time on a 24-hour clock, an elapsed time in hours, and a percent with `%`. The formula bar shows the same text, also for such cells in a workbook that you open. A currency amount shows as a plain number. A plain number that you type in a percent cell is not scaled.

## Formula bar

You can also edit the active cell in the formula bar. When you type in its content field, the edit opens over the cell, and the grid shows the same text as you type. Press Enter to commit and move down, Tab to commit and move right, Shift with either to move back, Alt+Enter to add a line break, or Escape to cancel. The grid then takes the keyboard. If the editor cannot store the edit, the text and the keyboard stay in the field, and the status strip shows the reason.

A text with more than one line shows a line count. A press on it, or on the gap beside the field, puts the caret at the end of the line that the field shows. With Shift, while the field has the keyboard, the press extends the text selection to the end of that line. While an input method composes, Enter commits nothing. In view mode, the field is read-only.

### Show more lines

The content field shows one line. To read or edit a long formula, show more lines:

- Drag the lower border of the field down or up. The release sets the height, and Escape during the drag restores it.
- Press the arrow at the end of the field, or press the lower border twice, to switch between one line and the last height.
- In the field, press Control and Down to show more lines, and Control and Up to show one line. After you pick a cell for a formula, these keys move the picked reference to the edge of the data instead.
- With the keyboard in the grid, press Escape and then Shift+Tab to go to the **Formula bar height** control. Down and Up change the height by one line, Home and End go to the limits, and Enter or Space switches between one line and the last height. Escape returns to the grid, or to the open edit.

The field wraps its text and scrolls when the text needs more lines. The caret, the selection, and the open edit stay. The grid keeps at least half of its height, so a small window can show fewer lines, or only one. The editor instance keeps the height until it closes. The workbook doesn't store it.

### Hidden active cell

A sheet opens with a cell that shows as its active cell. When the file names a cell in a hidden row or column, such as a record that a filter hides, the next cell that shows takes its place. The open changes nothing in the workbook.

A hidden cell can still be active: after a reference in the name box, `select()`, or an undo, or when the sheet shows no cell. Then typing in the grid or in the formula bar changes nothing. `beginEdit()` and `setEditText()` return the refusal `hidden-entry`, whose `subject` names the cell, and the status strip shows the reason. Your code can still write such a cell with `enterValue(text)` or `enterValue(text, at)`.

## Name box

To go to a cell, type a reference in the name box and press Enter: a cell such as `B2`, a range such as `B2:C5`, whole columns such as `C:E`, whole rows such as `3:5`, or a reference with a sheet name such as `Sheet2!A1` or `'My sheet'!A1:B2`. Letters can be in any case. You can also type a defined name whose text is one reference with a sheet name, such as `Data!$A$1:$B$4`. A name that the shown sheet scopes comes before a workbook name. A sheet name before a defined name, such as `Data!Rates`, reads only the names of that sheet. To select several ranges, type their references with spaces between them, such as `B2:C4 E5` or `A:A C:C`. Each one is on the shown sheet, so a sheet name with a space cannot be one of them. The last one holds the active cell. When the selection has several ranges, the name box shows the active cell, and Enter with no typed text keeps every range.

If the text names no cell or range, the name box keeps your text and the status strip shows the reason. This also happens for a defined name that names a formula, several ranges, or a range on a sheet that is not a visible worksheet, and for a sheet that is not a visible worksheet. Press Escape to drop the typed reference.

## Edit from your own chrome

Your own chrome can do the same through the editor instance:

- `setEditText(text, { composing })` makes `text` the text of the open cell edit. With no open edit, it opens one over the active cell without taking the keyboard, and it returns the refusals of `beginEdit()`, such as `locked`, `view-mode`, `cell-alternate-content`, and `hidden-entry`. Pass `composing: true` while an input method composes in your field, and call it again with `false` when the composition ends, also when the field loses the keyboard or unmounts. Until then, every commit is refused with `composing`. A cancel of the edit, or a key in the cell editor, also ends it. A `text` that is not a string throws a `TypeError`.
- `commitEdit(move)` commits the open edit and moves the active cell `down`, `up`, `right`, or `left`, as Enter and Tab do. It returns the refusal `unfinished-name` for text such as `=su`, whose last name starts a function name and is not in the workbook. To store such a formula from code, use `enterValue(text)`. With no open edit, it only moves the active cell. When an open edit commits, or the active cell moves with no open edit, the grid takes the keyboard. A `move` that is not one of these values throws a `TypeError`.
- `selectReference(reference)` selects the range that a reference names, or returns the refusal `go-to-reference`, `go-to-name`, or `go-to-sheet`. It reads at most `MAX_GO_TO_LENGTH` (255) characters: a longer text is refused with `go-to-reference`.

The functions `editMoveOf(keys)`, `composesKey(event, composing)`, and `fieldHistoryKey(keys, typing)` give the key rules of the formula bar, so your field acts as the bar does. Their `keys` argument is a `FieldKeys`, which a DOM or React key event satisfies. `refusesEditText(code)` tells whether a refusal refuses the text of the open edit, so the field that shows it can be marked invalid. `refusesReference(code)` tells whether a refusal of `selectReference` refuses the typed reference, not the open edit. Import them, and the types `EditMove` and `EditTextOptions`, from `@xlsx-editor.dev/react`. `contentFieldText(text)` gives the start of a cell text that a content field holds: at most `MAX_CONTENT_FIELD_CHARS` (65,536) UTF-16 code units, with no half of a surrogate pair at its end. If the result is shorter than the text, make the field read-only, as the formula bar does. The edit keeps the complete text.

Inside `XlsxEditor.Root`, this field is a small form of the content field of the formula bar. It edits the active cell, commits and moves, cancels, and passes the history keys:

<!-- sample: guide-cell-field -->

```tsx
import {
  composesKey,
  editMoveOf,
  fieldHistoryKey,
  refusesEditText,
  useEditorSnapshot,
  useXlsxEditor,
} from '@xlsx-editor.dev/react';

function CellField() {
  const editor = useXlsxEditor();
  const snap = useEditorSnapshot();
  const text = snap.editText ?? snap.activeCell?.content ?? '';
  // Mark the field while the engine refuses the text of the open edit.
  const refusal = snap.editing ? snap.refusal : null;
  const invalid = refusal !== null && refusesEditText(refusal.code);
  return (
    <textarea
      rows={1}
      aria-label="Cell"
      aria-invalid={invalid || undefined}
      value={text}
      onChange={(e) => editor?.setEditText(e.currentTarget.value)}
      onKeyDown={(e) => {
        if (!editor || composesKey(e.nativeEvent, false)) return;
        const history = fieldHistoryKey(e, snap.editing);
        const move = editMoveOf(e);
        if (history) {
          e.preventDefault();
          if (history === 'undo') editor.undo();
          else editor.redo();
        } else if (move) {
          e.preventDefault();
          editor.commitEdit(move);
        } else if (e.key === 'Escape') {
          e.preventDefault();
          editor.cancelEdit();
        }
      }}
    />
  );
}
```

The sample is a text area, so it keeps the line breaks of a cell. An edit that opens clears an earlier refusal, so the mark shows only a refusal of this edit. The sample keeps the mark until the next commit or cancel; the formula bar removes it when the text changes. The sample does not report a composition or add a line break on Alt+Enter: the formula bar also calls `setEditText(text, { composing })` for each composition.

## The ref

The ref is small: `load()`, `save()`, `saveInTasks()`, `getEditor()`, `focus()`, and `snapshot()`. Call the editing commands on the editor instance that `getEditor()` returns. The ref differs from the DOCX Editor ref in these ways:

- It has no `exec()`. Each command is a typed method of `XlsxEditorInstance`, and the engine has no command union to dispatch on. To run a toolbar slot, use `useEditorCommand`.
- It has no `getDocumentHandle()`. Read the state with `snapshot()`, and edit through `getEditor()`.
- `save()` is synchronous, as in PPTX Editor. DOCX Editor's `save()` returns a promise, so the save in short tasks has its own name here, and `save()` keeps its synchronous result. `saveInTasks()` writes the same bytes in short tasks, so the page stays responsive during the save of a large workbook. It resolves to a `SavedWorkbook`, or to `null` when the save is refused.
- `load()` returns a promise of the snapshot after the open, or `null` before the editor mounts. Opening a workbook loads fonts and parses the package asynchronously, so the caller can wait for the result. If the file passes a limit of the editor, the snapshot turns `failed` with the code `package`, and `failure.limit` names the limit, such as `xml.maxBytes`. If an XML part did not read, `failure.part` names it, such as `/xl/sharedStrings.xml`. The editor then shows that the file is too large to open, with the part and the limit, as DOCX Editor does for a file that is too large. `failure.detail` is for logs only. If a styles part, a theme part, a drawing, or another relationship part passes a limit, the workbook opens without that part, and a save keeps its bytes. `snapshot().partsPastLimit` lists each such part with its `kind` and its `limit`, as a `PartPastLimit` type, and the editor shows a notice that names the part. Each message shows a part name through `displayName` from `@xlsx-editor.dev/core/editor`: it drops control characters and bidirectional format controls, and cuts the name to 64 characters. If you show `failure.part` or a `PartPastLimit` part in your own message, pass it through `displayName` too. The [workbook limits](https://github.com/eigenpal/xlsx-editor/blob/main/docs/site/content/workbook-limits.mdx) page lists the limits and their values.

## Save the workbook

To get the edited workbook, call `save()` on the ref. The [package README](../README.md#edit-and-save) has a sample.

The bytes keep the kind of the opened package: a workbook (`.xlsx`) stays a workbook, a template (`.xltx`) stays a template, and a macro-enabled workbook (`.xlsm`) or template (`.xltm`) keeps its macro part and content type. Name the file with the extension of `snapshot().workbookKind`, and with the macro-enabled extension when `snapshot().macroEnabled` is true. If the workbook already has a shared string table, text that an edit adds to it stays in the saved file after an undo of the edit, because the editor never removes items from a table that it opened. If the edit created the table, the undo removes the table, with its relationship and content type.

## Rules for open edits and loads

These rules apply while a cell edit is open, while an input method composes, and while a workbook loads:

- `save()`, `select()`, `setActiveSheet()`, `setMode('view')`, and the format, clear, insert, and delete commands commit an open cell edit first. `enterValue()` without `at`, or with the cell of the open edit, also commits it first.
- If the editor cannot store that edit, these calls do nothing. `save()` returns `null`, `select()` and `setMode()` return `false`, and the commands return the refusal. The editor shows the reason.
- A refused save keeps its refusal in `snapshot().refusal` with `command` set to `save`, and the editor shows and announces "The workbook was not saved", with the reason. A host that tracks saves reads that field. A save that is refused during a load is shown and announced while the load runs, and clears when the load settles. A good save clears an older refusal.
- While an input method composes in the cell editor or the formula bar, `snapshot().composing` is true. Each of these calls is refused with the reason `composing`, as are `undo()`, `redo()`, `commitEdit()`, and `selectReference()`, because the composed text is not converted yet. `setMode('view')` returns `false` then, with no announcement.
- If the surface closes while an input method composes, through `detach()`, `destroy()`, or an unmount of `XlsxEditor.Content`, the editor drops the edit and stores nothing. It sets `snapshot().refusal` to the code `edit-dropped` and notifies the listeners while the surface is still attached, so `onChange` and the status strip see it. After `destroy()`, no listener is left to notify.
- `snapshot().refusal` holds the last refusal until one of these events clears it:
  - An edit that the editor stores.
  - A good save.
  - A copy or a cut that succeeds.
  - A change of the selection, the sheet, or the mode.
  - A cancel of the open cell edit.
  - A cell edit that opens, unless the refusal is `edit-dropped`.
  - The start or the settle of a load.
  - A new rename in the sheet tabs, when the refusal is the reason of an earlier refused rename.

  A new refusal replaces it, and so does `edit-dropped` when the editor drops an open edit with changed text. While a load runs, each new refusal has the code `loading`. To clear the refusal from your own chrome, such as when the user closes the control that it explains, call `dismissRefusal()` on the editor instance. It changes no cell.

- An edit (a typed value or formula, or a paste), a clear, or the clear of `mergeCells({ dropValues: true })` is refused with the reason `shared-formula` in these cases. The editor keeps each formula range whole.
  - The cell is the master of, or inside, an array or data table formula range. Its master can be inside `mc:AlternateContent`. An edit of that wrapped master itself is refused with `cell-alternate-content`.
  - The cell is a shared formula master whose text cannot be read.
  - The cell is a shared formula master, and a child has its `x:f` inside `mc:AlternateContent` in its cell. The editor cannot rewrite that child. A paste over the master is refused, also when it covers that child. A clear that also covers that child is refused with `cell-alternate-content`.
  - The edit would move the formula of a shared child out of the grid.

  Typing on such a cell opens no cell editor, except when the refusal comes from a shared child that would move out of the grid. That case is refused at the commit.

  An edit to any other shared formula master writes each child's own formula first, so the children keep their formulas.

  The refusal's `subject` names the cell or the formula range that blocks the edit, such as `Sheet1!A2:A3`. When a shared child blocks the edit of its master, the subject is the shared range that holds both cells, or the child cell when that range does not hold it. When one cell's formula blocks the edit of a shared formula master, the refusal's `causeCell` names that cell, such as `Sheet1!A3`, and `masterCell` names the master, such as `Sheet1!A2`. The message names both and tells you to leave the master out. That cell is a child inside `mc:AlternateContent`, a child whose formula would move out of the grid, or the master when its text cannot be read. In the last case, `causeUnreadable` is `true`, and the message says that the formula cannot be read.

  A refused clear, paste, or merge has `command` set to `clear`, `clearAll`, `paste`, or `merge`, so its message names that command. A refused commit of an open cell edit has `command: 'commit'`. The cell editor stays open, and the message tells you to cancel the cell edit.

  A cut and its paste follow these rules:

  - A cut runs the checks of a copy first, so a cut and a copy of one range give the same copy reason. For example, a cell whose formula is inside `mc:AlternateContent` gives `copy-wrapped-formula`.
  - A cut whose source the editor cannot clear is refused at the cut, with the code of that clear.
  - Every refusal of a cut has `command: 'cut'`. `refusalText` shows its message from `editing.cutRefused.<code>`, or from `editing.cutRefusedUnnamed.<code>` when the refusal names no cell. A `shared-formula` cut with `causeCell` and `masterCell` shows `editing.formulaCellRefused.cut` or `editing.formulaUnreadableRefused.cut`. Each message says that the cells were not cut.

    `CUT_REFUSAL_CODES` in `@xlsx-editor.dev/core/editor` lists the codes that have their own cut message. A `locked` cut has a protection message, and a cut with another store code, such as `style-limit`, shows `editing.cutRefused.other`. A refusal of the open cell edit that the cut commits first is not a refusal of the cut. It has `command: 'commit'` or no command.

  - The paste of a cut clears the source cells that it does not write. So a paste over part of the source is refused with the code of that clear, such as `locked` or `shared-formula`, when that clear alone is refused.

- A cell can hold data in a form that the editor cannot update. That is other markup compatibility content, such as a formula in `mc:AlternateContent`. It is also an element in another namespace that holds `x:f`, `x:v`, or `x:is`. Typing on that cell opens no cell editor.

  A value edit and a paste onto it are refused with the reason `cell-alternate-content`. So is a clear of it while it holds a value, and a cut of it, except a cut of a cell whose formula is inside `mc:AlternateContent`. That cut is refused with `copy-wrapped-formula`, as its copy is.

  The refusal's `subject` names the sheet and the cell, such as `Data!B5`. Such a refusal of a clear, a cut, a paste, or the clear of `mergeCells({ dropValues: true })` has `command` set to `clear`, `clearAll`, `cut`, `paste`, or `merge`, so its message names that command. A refused commit of an open cell edit has `command: 'commit'`, and its message tells you to cancel the cell edit. The snapshot field `selectionContentBlocked` names the first such cell of the selection that holds a value, or is null.

- `redo()` commits no changed edit. If the open edit holds changed text, it returns the refusal `edit-pending`. An open edit with no change closes first.
- `undo()` commits no open edit. If the open edit holds changed text, `undo()` cancels the edit, the cell shows its content again, and the history does not change. If the open edit holds unchanged text, `undo()` closes it and undoes the last stored edit.
- When a new workbook starts to load, the editor drops an open edit at once with the refusal `edit-dropped`. While the load runs, the editor shows each refusal under the loading text and announces it. When the load settles, ready or failed, the other refusals clear. The refusal `edit-dropped`, and `snapshot().editDropped`, stay until the next command after the load, done or refused, an edit that the editor stores, or a selection change, or the next load, so the status message still shows that the typed text was not stored.

  `close()` drops an edit in the same way, and the empty message shows it. Until the load settles, every command is refused with the reason `loading`: the edit commands, `undo()`, and `redo()` return it, `save()` returns `null` with a refused save, `select()` and `setActiveSheet()` return `false`, `setZoom()` does nothing, and the toolbar disables its controls with the reason `loading`.

## Undo and redo

After an undo, the editor selects the selection that the edit started from, on its sheet, and scrolls its active cell into view. After a redo, it selects the selection that the edit ended with. An edit that `enterValue(text, at)` writes to another cell than the active one keeps no selection, so its undo and redo leave the selection as it is. When an undo or a redo changes a sheet that is not shown, such as a hidden sheet, or a sheet whose edit kept no selection, the editor stays on the shown sheet and announces the name of the changed sheet. A redo of a sheet rename selects on the new name, and a redo of a sheet add shows the added sheet. An undo or a redo of a sheet add or delete announces the change, the name of that sheet, and the sheet that shows.

## Screen readers

The grid has a live region for screen readers. It says the active cell or the selection when the selection moves.

When the focus enters the grid from another control, such as with Tab or F6, the live region says the active cell, or the selection with its active cell. If the step that moved the focus already says something, such as a press on a sheet tab or Enter in the formula bar, the live region says only those words. If a toolbar menu applies a format and gives the grid the focus, the live region says the change after the grid updates, or the active cell when the change keeps its shown text. A press on the grid says the cell that it selects, also when it is the active cell.

An edit, such as a number format or a typed entry, can change the shown text of the active cell. The live region then says the active cell and its new text once, after the grid updates. A format or a clear on a selection of many cells also says its active cell. A paste says the pasted selection.

When Enter or Tab moves the active cell inside a selection of many cells, the live region says the selection with the new active cell. A paste that changes cells in such a selection does the same. An undo or a redo says its step, and the active cell when the step changed its text. An edit that keeps the shown text says nothing, except a decimal step or a number format change. That edit says that the decimal places increased or decreased, or that the number format changed. A select of the same selection again also says nothing while the live region still holds its words.

The grid's accessible description says how to leave the grid: press Escape and then Tab or Shift+Tab, or press F6. F6 moves to the next region of the editor, so it leaves the grid when your layout has a toolbar, a formula bar, or a footer. When Escape arms the exit, the live region says to press Tab or Shift+Tab, and a cue over the foot of the grid shows the same words until the exit is used or canceled.

Some screen readers take Escape in their own modes. If the hint does not come, press F6, or press Home and then Shift+Tab. If your page handles Escape before the grid, such as in a `keydown` listener in the capture phase, call `preventDefault()` when you use the key. Otherwise the same Escape also arms the exit.
