---
'@xlsx-editor.dev/core': minor
---

Sort the complete records of a worksheet list that is not a table with `sortWorksheetFilter`. The operation uses the filter range of the worksheet, keeps the hidden state of each record, and refuses active criteria, a stored sort state and references to some of the records. It moves hidden records only with `confirm: 'move-hidden-rows'`. Use `worksheetRowVisibility` to list them first.
