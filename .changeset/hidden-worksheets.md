---
"@dattum/core": minor
"@dattum/dom": minor
"@dattum/react": minor
"@dattum/xlsx": minor
---

Keep worksheet visibility in core snapshots and use visibleSheets for navigation. The presenter, name box, tab strip and picker skip hidden sheets. Version 1 rooms and XLSX writers refuse workbooks with hidden sheets to prevent silent exposure.

Use the includeHiddenSheets option on importXlsx to retain hidden worksheets. Disclose the hidden count when offering the original. Hidden rows and columns still prevent import, including XML flags surrounded by whitespace.
