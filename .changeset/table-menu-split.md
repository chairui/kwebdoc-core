---
'@kwebdoc/core': patch
---

Implement real cell splitting via a kdocs-style rows/columns dialog (`splitCellInto`), and make "distribute columns evenly" affect the whole table when no cell range is selected. Both fixes are used by the Vue and React table menus.
