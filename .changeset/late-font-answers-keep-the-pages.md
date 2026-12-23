---
'@docx-editor.dev/core': patch
---

Keep the pages when a font resolver answers for later text while a document opens. The first answer and the answers joined to it carried different epochs, so the opening pages were laid out again although none of their fonts had changed.
