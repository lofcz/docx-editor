---
"@docx-editor.dev/core": minor
---

Show and print the paper pages of an open document from the editor's own layout.

`openPaperPages(surface)` lays the document out without the room that block controls take and without folded content, and can print a projection of it. When the screen shows nothing of its own, both views share one layout. `mountPaperView` shows these pages, `printPaperPages` opens the browser's print dialog, and `paperMarkupParts` gives them as HTML documents with their fonts and pictures for a PDF service.
