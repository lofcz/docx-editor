---
'@docx-editor.dev/core': minor
---

A document asks for the fonts of the styles its text uses, not of every style it defines. A style's font is asked for when text first gets the style. `TreeDocxSession` has `textFonts()` for these families. The browser's installed fonts are read only for a family whose fallback has a face.
