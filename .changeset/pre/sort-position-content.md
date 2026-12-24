---
'@xlsx-editor.dev/core': patch
---

Refuse a sort when a data consolidation, a linked control or shape, a query parameter, a scenario, a smart tag, a pivot table or a relative defined name uses a record by its position, so none of them reads another record after the sort.
