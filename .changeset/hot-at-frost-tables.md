---
"@kwebdoc/core": patch
---

Align WPS-generated HOT/AT/frost-point tables with kdocs: honor explicit `tblCellMar left/right=0` for all cells so superscript markers no longer wrap to a new line; collapse trailing empty paragraphs in those cells so data rows keep their DOCX `trHeight`; degrade `w:tblpPr` floating tables to normal full-width tables when the table plus its wrap gaps leaves no readable side column (matching kdocs, where notes stay below the table instead of wrapping to its right); and size/scale tables against the content width of their **own section** rather than the document's first section, so tables on landscape sections span the full text column instead of being squeezed into the portrait cover's width.
