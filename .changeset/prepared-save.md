---
'@docx-editor.dev/core': minor
---

Add `prepareSave()` to the paginated surface and `writePreparedPackage()` to the store. A host can write the file of a save in a worker, with the same bytes as `save()`. A save that sets the height of a fitted text box now also exports review references.
