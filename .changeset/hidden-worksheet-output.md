---
"@dattum/xlsx": minor
---

Use `reviewXlsxExport` to check formulas and summarize the proposed file without writing it. After confirmation pass `source: "new"` and `includeHiddenSheets: true` to export an authored workbook with hidden sheets. Imported hidden originals remain ineligible. Check the opening sheet and complete worksheet list before and after transfer to the XLSX worker. Pass an immutable workbook snapshot with ordinary data properties. Handle unsupported content and workbook size limits using the export error code.

Supply `includeHiddenSheets` as an ordinary own option in both directions. The reader checks the opening tab, hidden counts, dialect declaration, pivot fields and report endpoints before handing the result to the editor.
