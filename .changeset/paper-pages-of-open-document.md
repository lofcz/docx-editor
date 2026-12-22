---
"@docx-editor.dev/core": minor
---

Show and print the paper pages of an open document from the editor's own layout.

`openPaperPages(surface)` lays the document out without the room that block controls take and without folded content, and can print a projection of it. `mountPaperView` shows these pages, and `sheetsIn(document)` builds them for the browser's printer or a PDF service. When the screen shows nothing of its own, both views share one layout.
