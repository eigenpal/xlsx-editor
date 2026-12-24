---
'@xlsx-editor.dev/core': minor
'@xlsx-editor.dev/react': minor
'@xlsx-editor.dev/vue': minor
'@xlsx-editor.dev/i18n': minor
---

Sort and filter the table at the active cell from the toolbar, the new Data menu or the grid context menu, and see a status message while a filter on the sheet is active, also one from the file, or while a table has hidden records. After a confirmation, the dialog shows every record that was hidden in the file. The new slot is `table.filter`, with the parts `Toolbar.SortAndFilter`, `Menu.Data` and `Menu.SortAndFilter`. Hide the slot or the menu to keep the earlier chrome.
