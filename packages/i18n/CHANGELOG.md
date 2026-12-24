# @xlsx-editor.dev/i18n

## 0.1.0-beta.3

### Minor Changes

- 91ae1b3: The undo history keeps at most 256 MiB of estimated bytes, or the new `historyByteLimit`, and refuses an edit that cannot fit with the new code `history-limit`.
- 67223da: Show a notice when a typed or pasted value replaces a formula in a calculated table column, and say that Undo restores it.
- be1071d: Edit > Copy and Edit > Cut report a failed write of the system clipboard with the new refusal code `clipboard-write`, and a cut moves nothing until its write succeeds.
- 4b3674a: Use `connectEditor`, `followViewport`, and `createWatchClient` to send edits, clears, undo and redo, show confirmed results, and explain session refusals.
- 5264418: Read localized calculation notices in both editors, including pending edits, cancelled runs, formula errors and results confirmed for the current view.
- 9b6ce89: The editor refuses a formula with a character such as × or a curly quote outside quoted text, keeps the draft, and shows what to type instead.
- 9b6ce89: The editor suggests a function name after a repeated letter and explains how to separate arguments with commas.
- 61b2ded: Worksheets open on a visible cell and refuse direct input in hidden cells with the code `hidden-entry`.
- 61b2ded: Clear, format, copy, cut and paste skip hidden cells and preserve the data in filtered records.
- b4f6ceb: The editor keeps messages below the grid, so custom layouts should place `StatusMessage` after `Content`.
- 9b6ce89: When an argument is missing, the editor keeps the formula open and names the argument to add.
- 3762c60: The editor shows how to finish or cancel a formula when you visit another worksheet.
- fadf08d: Check the status strip or `pasteBelowTable` to see when pasted data stays outside the table above it.
- 9b6ce89: Pick and highlight cell ranges, complete function and defined names, and see ƒx for a formula without a result.
- 3762c60: Pick cells and ranges on another sheet while you type a formula, with the original cell, the insertion point, and the function list in the formula bar.
- e2c1455: Check the status strip or `pivotNotice` for stored, missing, unreadable, or outdated pivot table results.
- 45aa587: The footer shows totals for visible numbers and keeps the selection in view when it grows taller.
- 3620775: Each visible formula result that can be out of date or missing now has a corner mark, and the notice names the mark and says how to update the results.
- 4eec481: Sort and filter the table at the active cell from the toolbar, the new Data menu or the grid context menu, and see a status message while a filter on the sheet is active, also one from the file, or while a table has hidden records. After a confirmation, the dialog shows every record that was hidden in the file. The new slot is `table.filter`, with the parts `Toolbar.SortAndFilter`, `Menu.Data` and `Menu.SortAndFilter`. Hide the slot or the menu to keep the earlier chrome.
- 85dd0a6: Check the status strip when a typed or pasted number, date, or time, such as `1,2` or `2026-02-31`, stays text that totals can leave out.
- cc6be2f: Say that the editor cannot check a chart or linked content that it cannot read, and use neutral words for refused sheet range edits.
- 4eec481: Sort and filter a list that has a worksheet filter and no table from the toolbar, the Data menu or the grid context menu. The dialog shows the filter range, names a value below it, and asks before a sort moves a record that is hidden or has a row height of 0. The status strip says when the list has hidden rows and no active filter. `EditorSnapshot.activeWorksheetFilter` gives the range and the state of the filter, and `worksheetFilterItems` lists the values of a column.

### Patch Changes

- 9b6ce89: Use the arrow keys to move a selected reference, F2 to edit the text and Escape to hide argument help.
- be1071d: Editor listeners hear each command once, after it returns, so they no longer change the cells of the command that they heard, and a delayed Edit > Paste lands only on the target of the press or is refused with `stale-revision`.
- 4eec481: The sort and filter dialog shows **Select all** as partly selected while a value is not selected. **Select all** also selects the values that show no record, and equal selections always give an equal result: with every value selected, the column has no filter. The dialog turns the sort off with the reason while a filter is active, says when a sort moves no record, and names each record with a row height of 0 in a table or a worksheet list, because no filter can show it. It says that filters were cleared only if one was active. It refuses a filter that only such records match. The values that you select stay the filter of their column when you clear the filter of another column, also when no other value can show. A clear of one column says when another column filter is still active. The screen reader announcement of a sort or a filter stays after the dialog closes. When every record shows after a filter action, the announcement says so in place of a count of 0.
- e900ce0: Create, resize, extend, rename, convert and delete tables through undoable workbook transactions with explicit refusal messages.

## 0.1.0-beta.2

### Patch Changes

- 4b61d19: The README of each package now states that the package is a beta and is not ready for production use.

## 0.1.0-beta.1

### Minor Changes

- 2cc37c1: A catalog with a right-to-left `_lang` or `_dir` now mirrors the chrome. The grid keeps a left-to-right layout. Add `LocaleProvider`, `useChromeTranslate`, and `useChromeDir`. Add a `t` prop of type `ChromePartTranslate` to the toolbar, the formula bar, the sheet tabs, the zoom control, and the status message. `useChromeTranslate` returns a `ChromeTranslate`, which always returns a string. `useTranslation()` now also returns `catalogue`, `lang`, and `dir`. The root's `locale` now merges onto the catalog of an outer `LocaleProvider`. Add `formatMessage`, `localeDirection`, `catalogDirection`, and `chromeDirection` to `@xlsx-editor.dev/i18n`.
- 634b50e: Add the grid context menu: a secondary press, Shift+F10, or the Menu key opens clipboard, row, column, clear, merge, and number format rows, which hosts hide, replace, extend, or remove through `XlsxEditor.ContextMenu` and the `contextMenu` prop.
- fc57e49: The font color and fill color controls are now split buttons with the color picker of the DOCX and PPTX editors: Automatic or No fill, the workbook theme colors with tints and shades, the standard colors, and a custom hex color. `Toolbar.FontColor` and `Toolbar.FillColor` take `icon`. The snapshot has `themeColors`, and core exports the headless picker (`colorPickerGrid` and its helpers). The grid shows its focus ring only when the keyboard moves the focus to it, not after a click on a cell.
- ad70495: A macro-enabled workbook (`.xlsm`) or template (`.xltm`) now opens with its macro part kept as inert bytes and refuses structure edits that macro code can see, and a host that names the saved file from `workbookKind` must also read the new `snapshot().macroEnabled` to pick the `.xlsm` or `.xltm` extension.
- 5188a18: Add a menu bar with File, Edit, View, Insert, and Format menus (`XlsxEditor.Menu` in React, `XlsxEditorMenu` in Vue). The packaged editor now shows the menu bar by default. Pass `menu={false}` to keep the old layout. The default File > Open loads a file that the user picks, and it does not ask first about unsaved edits: pass `onOpen` to ask. F6 now moves the keyboard to the menu bar first. `XlsxEditorInstance` has a new `selectAll()` method. `CHROME_GROUPS`, `CHROME_SLOT_IDS`, and `ChromeSlotId` hold 12 more slots that only the menu bar shows, and `ChromeControlKind` has the new value `'open'`. Use `defaultChromeGroups()` for the groups of the preset toolbar. `ChromeGroupId` has the new values `'edit'`, `'view'`, `'sheet'`, and `'merge'`; `ChromeGroup` has the new field `contextual`, and `ChromeControl` the new field `defaultToolbar`. `ToolbarHost` has the new members `open` and `readClipboard`. `EditRefusalCode` has the new values `'clipboard-read'`, for a Paste whose clipboard read the browser refuses, and `'open-failed'`, for a picked file that the editor cannot open: the open workbook and its edits stay. `EditorFailure.code` has the new value `'read'`, for a picked file that the browser cannot read when no workbook is open. A host with an exhaustive switch over `EditorFailure.code` must handle `'read'`. The alignment rows are `menuitemradio`, and `Menu.Row` takes `selected` for a row of a one-of set.
- d558e11: Do the protection checks of a transaction once, not for each cell write. A workbook with a stored sheet name of more than 32,767 UTF-16 code units does not open, and the refusal names the limit `workbook.maxSheetNameLength`.
- ce9474a: A selection can now hold up to `MAX_SELECTION_RANGES` ranges, from a Control or Command press, the name box, `editor.selectRanges`, or `x:selection/@sqref` on open, with every range in `snapshot.selectionRef` and in the optional `ranges` and `activeRange` fields of `GridSelection` and `HistorySelection`, where a clear or a format applies to every range, a command that acts on one range refuses with `multiple-ranges`, a range past the limit refuses with `too-many-ranges`, and `mergeOps`, `unmergeOp`, and `structureOp` throw a `RangeError` for several ranges.
- 9e973a1: Add View > Headings, which shows or hides the row and column headings of the shown sheet and writes `x:sheetView/@showRowColHeaders`, so undo, redo, and save keep it. Add the `view.headings` slot, the `Menu.Headings` named row, the `setShowHeadings` op and editor method, `EditorSnapshot.headings`, and the `menu.headings` catalog key.

### Patch Changes

- ec46ef7: A sheet that the editor adds to a workbook with a chart, a pivot table, a chartsheet, or a data connection can now be renamed and deleted in the session, unless that content can refer to the sheet. Add `EditorSheet.editRefusal`, the reason of each sheet, which `sheetCommandState` reads; a sheet without it takes `sheetEditRefusal`, which now holds the reason of the sheets of the opened file only. The scan of a table, query table, drawing, or legacy drawing part now also reads a sheet name that a CDATA section, a comment, or a line break in an attribute splits, so a structural edit refuses in more cases.

## 0.1.0-beta.0

### Minor Changes

- 7c52f6d: Publish the first beta of the workbook editor engine and its React and Vue adapters.
