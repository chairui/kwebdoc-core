---
'@kwebdoc/core': patch
---

Do not auto-add a header divider line for blank/new documents. `defaultHF()` now sets `border: false` for both header and footer; DOCX imports with an explicit `w:pBdr` and user-selected line styles/colors still draw the divider normally.
