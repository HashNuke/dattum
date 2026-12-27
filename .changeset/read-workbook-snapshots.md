---
"@dattum/core": minor
"@dattum/xlsx": patch
---

Validate and freeze a workbook snapshot with `restoreWorkbook` without creating an editor.

Bind existing tables during import with `withImportedTable` without altering worksheet cells or advancing the revision.

Calculate one trusted table snapshot with `readTableSnapshot`, preserving stable record IDs without opening a subscription.

Validate cloned workbook data, imported tables and formatted output without creating a temporary editor. Verify local pivot reports against recalculated records in the same immutable snapshot.
