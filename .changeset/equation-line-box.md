---
"@docx-editor.dev/core": patch
"@docx-editor.dev/fonts": minor
"@docx-editor.dev/docx-to-pdf": patch
---

A line with an inline equation keeps the height it has in Word: the equation takes the line box of the font that the file names, not the taller one of the substitute face. Equations draw in Latin Modern Math, a face with serifs, where Cambria Math is not available. `@docx-editor.dev/fonts` ships it.
