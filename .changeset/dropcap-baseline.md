---
"@kwebdoc/core": patch
---

Align DOCX drop-cap rendering with kdocs:

- Parse `w:framePr/@w:position`, keep drop caps out of the normal body centering offset, and apply the default 0.15em lift when no explicit position is present.
- Draw the caret before a drop-cap glyph at kdocs' 0.8em glyph height instead of the generic 1.7em rule, which previously produced a 132px caret spanning 5+ body lines. Normal body carets are unchanged.
