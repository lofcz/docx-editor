---
"@docx-editor.dev/core": minor
---

`paperMarkupParts` hands out the sheets of a long document a few pages at a time, for a service that renders a PDF. Its memory does not grow with the document, and a font or picture is one resource for all parts. `PaperPages.sheetsIn` takes a range of pages.
