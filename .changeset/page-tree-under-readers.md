---
'@docx-editor.dev/core': patch
---

Reads by paragraph or content control (carets, line motion, highlights, the table of contents, change authors) look at the pages that show it, not at every page. The pages of a layout are a tree that the next layout shares, so an edit costs the pages it changed.
