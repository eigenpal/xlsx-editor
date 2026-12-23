---
'@xlsx-editor.dev/core': minor
---

Filter table records by stored text and blanks, read distinct values and preserve rows hidden in the file. A resize keeps each filter criterion on its original column. While a filter in the session hides rows, `convertTableToRange` and `deleteTable` refuse the table, `resizeTable` refuses to remove a record that the session filter hid, and `resizeTable` and `appendTableRows` refuse to grow the table past 100,000 records. Clear the filter first.
