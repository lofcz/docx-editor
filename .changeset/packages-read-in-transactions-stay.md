---
"@docx-editor.dev/core": patch
---

Keep a package that a transaction body reads with `currentPackage()` as it was when later operations of the same transaction stage. Its parts map changed in place, so a comparison of the package before and after an edit compared the same content.
