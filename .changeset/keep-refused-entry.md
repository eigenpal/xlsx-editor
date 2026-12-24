---
'@xlsx-editor.dev/core': patch
'@xlsx-editor.dev/i18n': patch
---

After typed text is refused with `hidden-entry`, Enter and Tab keep the selection and the message, in the grid and in the formula bar, so the next value does not replace another cell. A save or an autosave in between does not change this. `commitEdit(move)` returns that refusal. The message says which keys go on. After other words, such as the hint of Escape, the next of these keys announces the refusal again.
