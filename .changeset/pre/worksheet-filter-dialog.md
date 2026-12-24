---
'@xlsx-editor.dev/core': minor
'@xlsx-editor.dev/react': minor
'@xlsx-editor.dev/vue': minor
'@xlsx-editor.dev/i18n': minor
---

Sort and filter a list that has a worksheet filter and no table from the toolbar, the Data menu or the grid context menu. The dialog shows the filter range, names a value below it, and asks before a sort moves a record that is hidden or has a row height of 0. The status strip says when the list has hidden rows and no active filter. `EditorSnapshot.activeWorksheetFilter` gives the range and the state of the filter, and `worksheetFilterItems` lists the values of a column.
