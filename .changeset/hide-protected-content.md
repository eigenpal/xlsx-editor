---
'@xlsx-editor.dev/core': minor
'@xlsx-editor.dev/i18n': minor
'@xlsx-editor.dev/react': patch
'@xlsx-editor.dev/vue': patch
---

On a protected sheet, the formula bar, the cell editor, and screen reader text no longer show the content of a cell whose format hides it, and `snapshot().activeCellContentHidden` reports such a cell.
