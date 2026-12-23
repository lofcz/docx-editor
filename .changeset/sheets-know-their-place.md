---
'@docx-editor.dev/core': patch
---

The pages layer holds only the sheets near the view, so an edit or a new page no longer writes to every page of a long document. Every reader takes the place of a page from one page tree. A page is a strict containment box: its text can not cause layout of the other pages.
