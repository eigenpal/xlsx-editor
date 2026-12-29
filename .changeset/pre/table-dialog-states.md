---
'@xlsx-editor.dev/core': patch
'@xlsx-editor.dev/react': patch
'@xlsx-editor.dev/vue': patch
'@xlsx-editor.dev/i18n': patch
---

The sort and filter dialog shows **Select all** as partly selected while a value is not selected. **Select all** also selects the values that show no record, and equal selections always give an equal result: with every value selected, the column has no filter. The dialog turns the sort off with the reason while a filter is active, says when a sort moves no record, and names each record with a row height of 0 in a table or a worksheet list, because no filter can show it. It says that filters were cleared only if one was active. It refuses a filter that only such records match. The values that you select stay the filter of their column when you clear the filter of another column, also when no other value can show. A clear of one column says when another column filter is still active. The screen reader announcement of a sort or a filter stays after the dialog closes. When every record shows after a filter action, the announcement says so in place of a count of 0.
