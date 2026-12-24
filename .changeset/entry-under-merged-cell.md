---
'@xlsx-editor.dev/core': patch
'@xlsx-editor.dev/i18n': patch
---

Typed text is refused with `hidden-entry` when the selected rows or columns show only a merged cell that starts outside them, so no value goes under it. Shift with an arrow after a reference such as `2:2` no longer scrolls to the far edge of the sheet.
