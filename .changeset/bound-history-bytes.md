---
'@xlsx-editor.dev/core': minor
'@xlsx-editor.dev/i18n': minor
---

The undo history keeps at most 256 MiB of estimated bytes, or the new `historyByteLimit`, and refuses an edit that cannot fit with the new code `history-limit`.
