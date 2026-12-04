---
"@kwebdoc/core": patch
---

Add `superscript` / `subscript` commands that toggle `w:vertAlign` on the selection and expose `vertAlign` in editor state for toolbar active states. Clear-format now resets it too. The existing DOCX import / layout / render / export pipeline already handled vertical alignment.
