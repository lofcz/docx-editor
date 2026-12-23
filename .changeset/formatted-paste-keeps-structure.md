---
'@docx-editor.dev/core': patch
---

A formatted paste keeps more of its source. A selection from Google Docs, or any inline element around blocks, keeps its headings, paragraphs, lists and tables instead of landing as one paragraph. Headings from every source take the heading styles of the document, also under localized style ids, and a document without them gets the built-in ones. Pictures of a Word paste land from the `text/rtf` of the clipboard: `pasteRich` takes it as an optional third argument. A `<br>` that ends a block adds no line, and the text formatting of a page section reaches the blocks inside.
