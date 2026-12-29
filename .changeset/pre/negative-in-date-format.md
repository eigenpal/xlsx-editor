---
'@xlsx-editor.dev/core': patch
---

A copied negative date or time gives its value in `text/plain`, such as `-0.25` for a cell that shows `-6:00`, so a plain-text paste keeps a number. A negative number that a date format shows without its sign, such as -5 in `m/d/yyyy;@`, gives its value too. A value with three decimals copies with no separator, such as `-1125E-3`, so an editor with another number locale reads the same number.
