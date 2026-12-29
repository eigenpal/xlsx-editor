---
'@xlsx-editor.dev/core': patch
'@xlsx-editor.dev/i18n': minor
---

After text typed in a locked cell of a protected sheet is refused with `locked`, Enter and Tab keep the selection and the message, in the grid and in the formula bar, so the next value does not replace another cell. The message names the cell, also in `refusal.subject`, and says how to go on. After other words, such as the hint of Escape, the next of these keys announces the refusal again. With no typed text, the keys still pass locked cells, and `commitEdit(move)` returns the refusal only after typed text.
