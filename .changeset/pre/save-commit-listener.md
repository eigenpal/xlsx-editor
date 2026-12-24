---
'@xlsx-editor.dev/core': patch
'@xlsx-editor.dev/i18n': patch
---

Editor listeners hear each command once, after it returns, so they no longer change the cells of the command that they heard, and a delayed Edit > Paste lands only on the target of the press or is refused with `stale-revision`.
