# @xlsx-editor.dev/core

## 0.1.0-beta.3

### Minor Changes

- 91ae1b3: The undo history keeps at most 256 MiB of estimated bytes, or the new `historyByteLimit`, and refuses an edit that cannot fit with the new code `history-limit`.
- 67223da: Show a notice when a typed or pasted value replaces a formula in a calculated table column, and say that Undo restores it.
- be1071d: Edit > Copy and Edit > Cut report a failed write of the system clipboard with the new refusal code `clipboard-write`, and a cut moves nothing until its write succeeds.
- 4b3674a: Use `connectEditor`, `followViewport`, and `createWatchClient` to send edits, clears, undo and redo, show confirmed results, and explain session refusals.
- 5264418: Read localized calculation notices in both editors, including pending edits, cancelled runs, formula errors and results confirmed for the current view.
- 6d1169a: Add `readXlsxCounted`, which reads a package like `readXlsx` and also gives the compressed and expanded bytes, the parts, elements and cells read, and an accounted XML decode peak.
- 9b6ce89: The editor refuses a formula with a character such as × or a curly quote outside quoted text, keeps the draft, and shows what to type instead.
- 9b6ce89: The editor suggests a function name after a repeated letter and explains how to separate arguments with commas.
- 61b2ded: Worksheets open on a visible cell and refuse direct input in hidden cells with the code `hidden-entry`.
- 43fb9ac: Use `indexedCellRows` to read stored cells in a row interval without visiting empty rows.
- 61b2ded: Clear, format, copy, cut and paste skip hidden cells and preserve the data in filtered records.
- 9b6ce89: When an argument is missing, the editor keeps the formula open and names the argument to add.
- 3762c60: The editor shows how to finish or cancel a formula when you visit another worksheet.
- fadf08d: Check the status strip or `pasteBelowTable` to see when pasted data stays outside the table above it.
- 9b6ce89: Pick and highlight cell ranges, complete function and defined names, and see ƒx for a formula without a result.
- 3762c60: Pick cells and ranges on another sheet while you type a formula, with the original cell, the insertion point, and the function list in the formula bar.
- e2c1455: Read pivot table definitions, caches, and stored values without a refresh through the core store API.
- e2c1455: Use `WorkbookDocumentStore.saveCopy` to mark pivot caches for refresh after source edits and template resets.
- e2c1455: Check the status strip or `pivotNotice` for stored, missing, unreadable, or outdated pivot table results.
- e63dc26: Add `createSaveCopyStore` and `cachedResultsWrite`, which write verified formula results and calculation flags to a disposable save copy, outside the edit history and every client operation.
- 45aa587: The footer shows totals for visible numbers and keeps the selection in view when it grows taller.
- 6d1169a: The `store` entry now exports `holdsWrappedValue`, `wrappedFormulas`, `wrappedValue`, `sharedStringOrder`, `TABLE_REL` and `tableContentTypeTest`, and the `cascade` entry exports `cellStringItem` and `stringItemHidesText`, so a read-only reader can find stored values, wrapped content and table parts as the store does. The sheet index now also reports rows or cells inside an element of another namespace that a reader can unwrap as wrapped content; an element of another namespace that holds no SpreadsheetML element, such as an ignorable note, stays allowed.
- 4eec481: Show every hidden record of a table with the confirmed `showTableRows` operation, read in `available` how many records a filter can show for each value, find the rows with a height of 0 in `tableRowVisibility` with the reason `height`, and read in `rejection.about` what prevents a table sort.
- e372b36: Use `sortTable` to order complete table records by multiple stored values and save the sort conditions.
- 3620775: Each visible formula result that can be out of date or missing now has a corner mark, and the notice names the mark and says how to update the results.
- e8e12f9: Filter table records by stored text and blanks, read distinct values and preserve rows hidden in the file. A resize keeps each filter criterion on its original column. While a filter in the session hides rows, `convertTableToRange` and `deleteTable` refuse the table, `resizeTable` refuses to remove a record that the session filter hid, and `resizeTable` and `appendTableRows` refuse to grow the table past 100,000 records. Clear the filter first.
- 4eec481: Sort and filter the table at the active cell from the toolbar, the new Data menu or the grid context menu, and see a status message while a filter on the sheet is active, also one from the file, or while a table has hidden records. After a confirmation, the dialog shows every record that was hidden in the file. The new slot is `table.filter`, with the parts `Toolbar.SortAndFilter`, `Menu.Data` and `Menu.SortAndFilter`. Hide the slot or the menu to keep the earlier chrome.
- 85dd0a6: Check the status strip when a typed or pasted number, date, or time, such as `1,2` or `2026-02-31`, stays text that totals can leave out.
- e900ce0: Create, resize, extend, rename, convert and delete tables through undoable workbook transactions with explicit refusal messages.
- cc6be2f: Say that the editor cannot check a chart or linked content that it cannot read, and use neutral words for refused sheet range edits.
- 66062b9: Add file sessions for blank workbooks, templates, version-checked saves, recovery copies and optional autosave.
- 4eec481: Sort and filter a list that has a worksheet filter and no table from the toolbar, the Data menu or the grid context menu. The dialog shows the filter range, names a value below it, and asks before a sort moves a record that is hidden or has a row height of 0. The status strip says when the list has hidden rows and no active filter. `EditorSnapshot.activeWorksheetFilter` gives the range and the state of the filter, and `worksheetFilterItems` lists the values of a column.
- 4eec481: Filter a worksheet list that is not a table by stored text and blanks with `setWorksheetFilter`, `clearWorksheetFilter`, `reapplyWorksheetFilter` and the confirmed `showWorksheetFilterRows`. The operations change the filter that the worksheet has and keep rows hidden in the file.
- 4eec481: Sort the complete records of a worksheet list that is not a table with `sortWorksheetFilter`. The operation uses the filter range of the worksheet, keeps the hidden state of each record, and refuses active criteria, a stored sort state and references to some of the records. It moves hidden records only with `confirm: 'move-hidden-rows'`. Use `worksheetRowVisibility` to list them first.

### Patch Changes

- 3b408d2: The toolbar and menu bar no longer trigger a resize loop error when controls move into or out of the **More** panel.
- 9b6ce89: Use Left and Right to correct a formula after the editor refuses an incomplete entry.
- cc6be2f: Read a sheet reference in a CDATA section of a chart or linked part as stored, and keep external addresses out of refusal subjects.
- 4f12f26: A typed or pasted date such as `05/12/2026` reads in the day and month order of the cell's custom date format, such as `dd/mm/yyyy`, before the order of the number locale.
- a0c3081: The undo history counts the styles that the first format of a workbook creates, so undo and redo stay within the history byte limit.
- 85dd0a6: Type or paste a value over a cell whose earlier edit, clear, undo, or redo still waits in a connected editor, and the value applies also when it equals the last confirmed value.
- d41db3f: The connected example now shows the total in its cell number format and keeps the full value on save.
- be1071d: A secondary press on the grid fires `contextMenu` after the other editor handlers, and fires none when page code changes the shown sheet or the selection during the press.
- 4f12f26: A copied date gives its ISO 8601 text, such as `2026-12-05`, so a plain-text paste keeps the day in a cell or an editor with another date order, and keeps a time that the cell does not show.
- 1f5acad: Copy times and durations as text that preserves the elapsed hours, and keep the exact value of rounded or labelled amounts in mixed number formats.
- 4f12f26: The formula bar shows a date as `2026-12-05`, not as a serial number, when a later section of the number format shows it, as in `[=0]"-";dd/mm/yyyy`.
- da210ee: Reuse formula and edit checks for unchanged rows when an edit, undo or redo identifies the changed rows.
- be1071d: `destroy()` lets the listeners hear the commit of an open edit, or its refusal, while the workbook is still open, so a `change` listener can save it; then the snapshot is the empty snapshot in the editor's mode, and a load that was running or starts later opens nothing and resolves with it, instead of a stale `ready` workbook or a `loading` state that never settles.
- ffc74eb: A double-click opens the intended cell even when the previous edit moves the grid.
- 533870c: A double-click opens the cell editor when the grid repaints between two presses on the same cell.
- 34ced8a: A double-click or a double tap edits the cell that you press, even when the message of the previous edit covers that cell.
- 34ced8a: A drag or a triple-click that starts while an edit is open acts on the cells that you press, even when the edit moves the grid.
- 9b6ce89: Keep the start of a range when you hold Shift and press a cell to extend a reference in a formula, so `=SUM(D5:D14)` becomes `=SUM(D5:D24)`.
- 91ae1b3: Undo and redo take less time for large row edits and keep the same history limits.
- adf6d90: The editor preserves text and refuses new formulas when case conversion would turn other letters into a boolean or function name.
- 24b130c: Formula references and defined names now follow row edits when a row number starts with zeros.
- 33c7039: End moves the active cell to the last cell of its row that holds content, Home scrolls back to the first columns of a sheet with frozen columns, and Control+Home (Command+Home) scrolls back to the start of a sheet with frozen rows or columns.
- da210ee: Save time on edits, undo and redo by checking only the changed rows when the editor can identify them.
- fcf3e7e: After an edit, undo or redo, the editor reuses row offsets when it can verify unchanged heights.
- 4d33c35: The engine now indexes worksheet tables and filters without evaluating calculated columns or totals.
- 8ffda03: The active cell and the caret of an open cell edit stay in view when the editor gets narrower or shorter, and while typed text grows past the edge of the grid.
- bb1ac06: Text edits keep earlier cell values when the shared string table contains extensions from other namespaces.
- f31df45: The editor excludes development work counters from the distributed package.
- b4f6ceb: The editor keeps messages below the grid, so custom layouts should place `StatusMessage` after `Content`.
- 97b4864: The package excludes the new development counters for row and column changes.
- 4f12f26: A copied negative date or time gives its value in `text/plain`, such as `-0.25` for a cell that shows `-6:00`, so a plain-text paste keeps a number. A negative number that a date format shows without its sign, such as -5 in `m/d/yyyy;@`, gives its value too. A value with three decimals copies with no separator, such as `-1125E-3`, so an editor with another number locale reads the same number.
- 496a5ed: Canceling the number format dialog returns keyboard focus to its control or the active cell.
- da210ee: Reuse unchanged parts of the worksheet index when an edit, undo or redo identifies the changed rows.
- 9b6ce89: Use the arrow keys to move a selected reference, F2 to edit the text and Escape to hide argument help.
- e2c1455: Refuse structural edits when a damaged or missing pivot table part makes its references uncertain.
- 9d9232e: After you change a cell value with Enter or Tab, the next edit follows your click on the visible grid.
- e900ce0: A cell formula inside an `mc:ProcessContent` wrapper now counts as a formula: an edit marks the workbook for a full calculation on load, its stored value shows as a formula result, and a structural edit that would change it is refused.
- d76ca4b: The editor rejects HTTP, HTTPS, and FTP links without a host. It keeps the original targets when you save.
- 4eec481: Remove the worksheet filter flag when a clear removes the last filter criterion of a reopened workbook. The flag stays when the file shows another reason for it, such as an advanced filter.
- a0c3081: Undo and redo a large edit faster when nothing else changed since that edit.
- be1071d: Editor listeners hear each command once, after it returns, so they no longer change the cells of the command that they heard, and a delayed Edit > Paste lands only on the target of the press or is refused with `stale-revision`.
- 8b973dc: Clearing a range of shared formula masters takes less time, and its undo entry is charged once for each row.
- e900ce0: Table edits now read a shared formula child inside the edited table with the text of its master, and refuse a header value that markup compatibility content wraps.
- 535c0ea: Save verified results for shared formulas with equivalent group numbers and formulas that omit the optional group index.
- ce26367: Edits now match a shared formula child to its master by the number of its group index, and refuse a shared formula whose group or text they cannot read in one way.
- cc6be2f: Keep the cost of structure checks linear when many sheets or relationships link one drawing, also across edits.
- 91ae1b3: The shipped build no longer keeps the development work counters of cell reads, sheet protection, row heights, the layout of a window, automation reads and the undo history charge, so these paths do no counting work.
- 4eec481: Refuse a sort when a data consolidation, a linked control or shape, a query parameter, a scenario, a smart tag, a pivot table or a relative defined name uses a record by its position, so none of them reads another record after the sort.
- da210ee: Reuse existing shared string lookups when adding text to a workbook with a known item order.
- cc6be2f: List extension charts in the file inventory and refuse edits that could break chart or drawing references.
- 2cb9d84: Keyboard users can enter a submenu that hover opened, and the focus stays in the menu when that submenu closes.
- 2cb9d84: Submenus stay open after the first press or tap, and they no longer cover their row in a narrow window.
- 4eec481: The sort and filter dialog shows **Select all** as partly selected while a value is not selected. **Select all** also selects the values that show no record, and equal selections always give an equal result: with every value selected, the column has no filter. The dialog turns the sort off with the reason while a filter is active, says when a sort moves no record, and names each record with a row height of 0 in a table or a worksheet list, because no filter can show it. It says that filters were cleared only if one was active. It refuses a filter that only such records match. The values that you select stay the filter of their column when you clear the filter of another column, also when no other value can show. A clear of one column says when another column filter is still active. The screen reader announcement of a sort or a filter stays after the dialog closes. When every record shows after a filter action, the announcement says so in place of a count of 0.
- e900ce0: Table edits now read the first cell format for a number header, check only the members of a shared formula group, read linked markup compatibility choices under one configuration, and compare only the header cells that exist.
- e900ce0: A table edit refuses when a shared or wrapped cell formula, a row reference on another sheet, an escaped column name, or a conditional formatting threshold would change what it names, and an append checks row references as a resize does.
- e900ce0: A table resize refuses when it moves a formula cell with a table reference into or out of the table, and a column reference with padding or a table formula in an alternate form refuses an edit of what it can name.
- 34ced8a: A tap on a cell next to an open edit now commits the edit and selects the cell that you tap, and a double tap edits that cell. When the edit has a formula error, the tap keeps its text and the keyboard focus.
- 68f5865: Saved workbooks leave out typed text that no cell uses after an undo, an overwrite or a clear.
- e900ce0: Table edits now read formula text, shared and array formulas, and sheets that markup compatibility content wraps, and a formula in such a processed wrapper shows its stored value.
- Updated dependencies: @xlsx-editor.dev/i18n@0.1.0-beta.3

## 0.1.0-beta.2

### Minor Changes

- a45d826: `readXlsx`, `readXlsxSteps`, and `openAutomationHost` now also read an `ArrayBuffer`, and an `ArrayBuffer` or a `Uint8Array` of another window. Before, they failed with the reason `zip` and the detail `inflate-error` for a valid file.

### Patch Changes

- 4b61d19: The README of each package now states that the package is a beta and is not ready for production use.
- Updated dependencies: @xlsx-editor.dev/i18n@0.1.0-beta.2

## 0.1.0-beta.1

### Minor Changes

- ec46ef7: A sheet that the editor adds to a workbook with a chart, a pivot table, a chartsheet, or a data connection can now be renamed and deleted in the session, unless that content can refer to the sheet. Add `EditorSheet.editRefusal`, the reason of each sheet, which `sheetCommandState` reads; a sheet without it takes `sheetEditRefusal`, which now holds the reason of the sheets of the opened file only. The scan of a table, query table, drawing, or legacy drawing part now also reads a sheet name that a CDATA section, a comment, or a line break in an attribute splits, so a structural edit refuses in more cases.
- 2cc37c1: A catalog with a right-to-left `_lang` or `_dir` now mirrors the chrome. The grid keeps a left-to-right layout. Add `LocaleProvider`, `useChromeTranslate`, and `useChromeDir`. Add a `t` prop of type `ChromePartTranslate` to the toolbar, the formula bar, the sheet tabs, the zoom control, and the status message. `useChromeTranslate` returns a `ChromeTranslate`, which always returns a string. `useTranslation()` now also returns `catalogue`, `lang`, and `dir`. The root's `locale` now merges onto the catalog of an outer `LocaleProvider`. Add `formatMessage`, `localeDirection`, `catalogDirection`, and `chromeDirection` to `@xlsx-editor.dev/i18n`.
- 0401aad: A menu or toolbar list that a pointer press opens now takes the arrow keys, Enter, Space, and typed characters instead of the grid, a menu button or submenu whose rows are all disabled is disabled, the custom hex field takes a pasted `#RRGGBB`, the delete and clear rows show icons, and Enter after Tab returns to the column where the Tab moves started.
- cdbdd8f: A frozen band now starts at `x:sheetView/@topLeftCell`, so `FrozenPanes` has the new required `firstRow` and `firstCol` fields, and `rows` and `cols` now count the frozen lines from them, not from row 1 and column A.
- 634b50e: Add the grid context menu: a secondary press, Shift+F10, or the Menu key opens clipboard, row, column, clear, merge, and number format rows, which hosts hide, replace, extend, or remove through `XlsxEditor.ContextMenu` and the `contextMenu` prop.
- fc57e49: The font color and fill color controls are now split buttons with the color picker of the DOCX and PPTX editors: Automatic or No fill, the workbook theme colors with tints and shades, the standard colors, and a custom hex color. `Toolbar.FontColor` and `Toolbar.FillColor` take `icon`. The snapshot has `themeColors`, and core exports the headless picker (`colorPickerGrid` and its helpers). The grid shows its focus ring only when the keyboard moves the focus to it, not after a click on a cell.
- 3b7035c: Add the `Icon` component and the `ChromeIconName` type for a host's own controls, and give a `Toolbar.Action` outside the toolbar the hover, focus, pressed, and disabled states of a toolbar button.
- ad70495: A macro-enabled workbook (`.xlsm`) or template (`.xltm`) now opens with its macro part kept as inert bytes and refuses structure edits that macro code can see, and a host that names the saved file from `workbookKind` must also read the new `snapshot().macroEnabled` to pick the `.xlsm` or `.xltm` extension.
- 5188a18: Add a menu bar with File, Edit, View, Insert, and Format menus (`XlsxEditor.Menu` in React, `XlsxEditorMenu` in Vue). The packaged editor now shows the menu bar by default. Pass `menu={false}` to keep the old layout. The default File > Open loads a file that the user picks, and it does not ask first about unsaved edits: pass `onOpen` to ask. F6 now moves the keyboard to the menu bar first. `XlsxEditorInstance` has a new `selectAll()` method. `CHROME_GROUPS`, `CHROME_SLOT_IDS`, and `ChromeSlotId` hold 12 more slots that only the menu bar shows, and `ChromeControlKind` has the new value `'open'`. Use `defaultChromeGroups()` for the groups of the preset toolbar. `ChromeGroupId` has the new values `'edit'`, `'view'`, `'sheet'`, and `'merge'`; `ChromeGroup` has the new field `contextual`, and `ChromeControl` the new field `defaultToolbar`. `ToolbarHost` has the new members `open` and `readClipboard`. `EditRefusalCode` has the new values `'clipboard-read'`, for a Paste whose clipboard read the browser refuses, and `'open-failed'`, for a picked file that the editor cannot open: the open workbook and its edits stay. `EditorFailure.code` has the new value `'read'`, for a picked file that the browser cannot read when no workbook is open. A host with an exhaustive switch over `EditorFailure.code` must handle `'read'`. The alignment rows are `menuitemradio`, and `Menu.Row` takes `selected` for a row of a one-of set.
- 3b7035c: In a narrow panel, the toolbar now moves the font family and number format fields into its More panel before it moves whole groups, so bold, italic, and font color stay in the bar.
- d558e11: Do the protection checks of a transaction once, not for each cell write. A workbook with a stored sheet name of more than 32,767 UTF-16 code units does not open, and the refusal names the limit `workbook.maxSheetNameLength`.
- ce9474a: A selection can now hold up to `MAX_SELECTION_RANGES` ranges, from a Control or Command press, the name box, `editor.selectRanges`, or `x:selection/@sqref` on open, with every range in `snapshot.selectionRef` and in the optional `ranges` and `activeRange` fields of `GridSelection` and `HistorySelection`, where a clear or a format applies to every range, a command that acts on one range refuses with `multiple-ranges`, a range past the limit refuses with `too-many-ranges`, and `mergeOps`, `unmergeOp`, and `structureOp` throw a `RangeError` for several ranges.
- 3b7035c: Add `renderPreview` on the editor instance, which paints a preview of a sheet for a host surface, and the `SheetPreview` part, which also paints the preview again after each edit.
- 2228c73: Add a named toolbar part for each slot, such as `Toolbar.Bold`. A slot now takes `icon`, `asChild`, `className`, and `overflowContent`. Add `Toolbar.Action` and `Toolbar.Separator`. `Toolbar.Group` now takes `priority`, `pinned`, and `overflowContent`. Behavior change: a host group with no `priority` now leaves the bar before every built-in group.
- 9e973a1: Add View > Headings, which shows or hides the row and column headings of the shown sheet and writes `x:sheetView/@showRowColHeaders`, so undo, redo, and save keep it. Add the `view.headings` slot, the `Menu.Headings` named row, the `setShowHeadings` op and editor method, `EditorSnapshot.headings`, and the `menu.headings` catalog key.

### Patch Changes

- 2cc37c1: A jump to a far cell now scrolls all the way.
- 958014c: Show the last row after a jump to it on a sheet past the scroll limit, clip each row and column heading to its pane, delete a sheet together with its drawing and images, keep a number on one line with wrap text, show a line break in text that does not wrap as a space, and turn on wrap text when the cell editor commits a line break.
- a0e40e1: A sheet with frozen panes now opens at the scroll position that the file stores in `x:pane/@topLeftCell`, with the active cell of the active pane's selection.
- 3b7035c: An Escape that closes an open menu or toolbar list while the keyboard is in the host page now has its default prevented, so a host handler that closes its own panel on Escape can check `defaultPrevented` and keep the panel open.
- d5a146a: A disabled add-sheet button, in view mode or with a locked workbook structure, now fades as a disabled toolbar button does, and a chartsheet tab takes the subtle text color. Neither highlights on hover.
- 3440385: The status strip takes no vertical space when it shows no message, so the grid starts right under the formula bar, and its live status nodes stay mounted.
- 7fd7e8b: Refuse a workbook whose zip entry name starts with a slash.
- Updated dependencies: @xlsx-editor.dev/i18n@0.1.0-beta.1

## 0.1.0-beta.0

### Minor Changes

- 7c52f6d: Publish the first beta of the workbook editor engine and its React and Vue adapters.

### Patch Changes

- Updated dependencies: @xlsx-editor.dev/i18n@0.1.0-beta.0
