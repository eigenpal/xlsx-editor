---
'@xlsx-editor.dev/core': patch
---

A cell formula inside an `mc:ProcessContent` wrapper now counts as a formula: an edit marks the workbook for a full calculation on load, its stored value shows as a formula result, and a structural edit that would change it is refused.
