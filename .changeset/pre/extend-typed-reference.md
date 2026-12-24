---
'@xlsx-editor.dev/core': patch
'@xlsx-editor.dev/react': patch
'@xlsx-editor.dev/vue': patch
---

Keep the start of a range when you hold Shift and press a cell to extend a reference in a formula, so `=SUM(D5:D14)` becomes `=SUM(D5:D24)`.
