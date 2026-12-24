---
'@xlsx-editor.dev/core': patch
---

After typed text is refused with `shared-formula` or `cell-alternate-content` before a cell editor opens, Enter and Tab keep the selection and the message, in the grid and in the formula bar, so the next value does not replace another cell. This applies to a cell of an array formula or data table range, a shared formula master that cannot change alone, and a cell with alternate content. With no typed text, the keys still move, and `commitEdit(move)` returns the refusal only after typed text.
