---
'@docx-editor.dev/core': patch
---

Line breaking does less for each word and each paragraph: words of one style share their line box, a property is written into a cache key once, and the rules of the compatibility mode are looked up once.
