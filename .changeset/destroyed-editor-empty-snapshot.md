---
'@xlsx-editor.dev/core': patch
---

`destroy()` lets the listeners hear the commit of an open edit, or its refusal, while the workbook is still open, so a `change` listener can save it; then the snapshot is the empty snapshot in the editor's mode, and a load that was running or starts later opens nothing and resolves with it, instead of a stale `ready` workbook or a `loading` state that never settles.
