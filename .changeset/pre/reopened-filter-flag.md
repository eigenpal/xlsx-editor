---
'@xlsx-editor.dev/core': patch
---

Remove the worksheet filter flag when a clear removes the last filter criterion of a reopened workbook. The flag stays when the file shows another reason for it, such as an advanced filter.
