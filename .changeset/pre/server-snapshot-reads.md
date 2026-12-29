---
'@xlsx-editor.dev/core': minor
---

The `store` entry now exports `holdsWrappedValue`, `wrappedFormulas`, `wrappedValue`, `sharedStringOrder`, `TABLE_REL` and `tableContentTypeTest`, and the `cascade` entry exports `cellStringItem` and `stringItemHidesText`, so a read-only reader can find stored values, wrapped content and table parts as the store does. The sheet index now also reports rows or cells inside an element of another namespace that a reader can unwrap as wrapped content; an element of another namespace that holds no SpreadsheetML element, such as an ignorable note, stays allowed.
