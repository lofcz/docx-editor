---
'@docx-editor.dev/core': patch
---

Text is broken into lines with far less work, so a large paste, an opening and a long document show their pages sooner. The words of a run are measured together: a character that no neighbour can change keeps its own advance, and the other words are shaped in one call. A line of plain words is placed as one span, and the word that crosses its end opens the next line without a trial of every line-end rule. The line records of a paragraph are made when somebody reads them. `TextShaper` has the optional members `ownAdvance` and `advances`; a shaper without them works as before.
