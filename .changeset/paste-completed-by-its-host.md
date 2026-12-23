---
'@docx-editor.dev/core': minor
---

`pasteRich` takes a `stage`: your code completes a pasted fragment inside the paste's own transaction, for example to give copied blocks new ids. The document never shows the content without that step, and one layout and one undo step hold both.
