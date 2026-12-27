---
"@dattum/core": minor
"@dattum/dom": minor
"@dattum/react": minor
"@dattum/xlsx": minor
---

Keep a separate content revision when worksheet visibility changes. Use the document revision to validate an action and the content revision to inspect saved formula results.

Stop selection and resizing gestures when a grid loses capture during a worksheet change.

Keep original hidden worksheet counts through XLSX imports and snapshot restoration. Current writers and version 1 rooms refuse these snapshots even after all sheets become visible.

Opt into Hide and Show on newly authored workbooks. Use the original revision and worksheet ID for the choice. Review changes to visibility separately from edits on hidden worksheets.

Use `createRestorableXlsx` for one Show-only session per original opt-in XLSX import. Custom file readers can explicitly verify their own files before calling `createRestorableWorkbook` in core.

Use `sheetVisibilityCommands` with `chooseHiddenSheet` for an accessible, searchable list of ordinary hidden worksheets.

Use the optional visibility commands inside All sheets with either the plain DOM binding or React SheetStrip.

Give each feedback Undo action its own accessible label, including merge and worksheet visibility edits.

Keep the last command in view when opening a long menu with the keyboard.
