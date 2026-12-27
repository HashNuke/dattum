# @dattum/core

## Unreleased

### Added

- Pass an optional `AbortSignal` to `feedback.confirm(question, signal)` to withdraw a single pending choice. The channel stays open for the next question or notice.
- Calculate a named table once with `readTableSnapshot`. It returns immutable records in worksheet order without subscribing to an editor. Use it only with permission to evaluate the entire workbook, including hidden worksheets.
- Bind an existing table during import with `withImportedTable`. It keeps revision zero, preserves saved results and rejects a missing or incorrect calculated column. Continue using `editor.defineTable` for live edits.
- Use `restoreWorkbook` to validate and freeze a cloned workbook, including hidden worksheets, without starting an editor. Existing editors accept the restored snapshot directly.
- Use `FeedbackMessage.undoLabel` as the accessible name of a revision-bound Undo action. A reviewed merge supplies “Undo merge”. Use a neutral name when a host omits the label.
- Share `sheetVisibilityCommands` between a View menu and an independent tab control. Search ordinary hidden sheets with up to 50 results per page and cancel a stale choice when the selection or workbook changes.
- Use `createRestorableWorkbook` in a custom file reader after verifying that the user may show hidden sheets. The separate editor allows reversing Show through history.
- Opt into `visibility: true` on a new workbook to hide and show ordinary sheets. Each view retains its own cursor. Pending inputs in any view prevent changes to visibility. Handle `SheetVisibilityError` for recovery.
- Handle `sheet.action === "visibility"` separately from `"add"` and `"remove"` in change subscribers. Compare `previous` and `value` by stable ID. A dirty tracker reports `visibility` independently of `sheets` and counts every changed cell, including those on hidden tabs.
- Use `book.contentRevision ?? book.revision` when inspecting saved formula results. Visibility-only edits keep their previous cache status. Continue passing `book.revision` to validate edits and reviews.
- Set `visibility` to `hidden` or `veryHidden` when creating a worksheet. Use `visibleSheets(workbook)` for navigation and keep the full workbook for snapshots and formulas. Presenters start on the first visible sheet. The address resolver, tabs and worksheet projections skip hidden targets. Leave at least one sheet visible. Save and restore `sourceHiddenSheets` with file-backed snapshots. Version 1 rooms reject both hidden worksheets and snapshots marked as originally containing them, even if all tabs are now visible.
- Trace formulas through hidden sheets to visible results. Use `hiddenMatches` to explain omitted destinations and check `more` even on an empty page. Replacement is unavailable if hidden matches are omitted or their impact is uncertain.
- Review visible changes and conditional rules while keeping hidden worksheets in the totals. Use `hiddenCells` on a change snapshot or `hiddenRules` on a conditional review to explain the difference.

### Fixed

- Ignore affirmative replies sent by a host while the view or question is being cancelled.

## 0.0.1 - 2026-12-27

### Added

- Edit sheets by coordinates or data grids by stable record ID and field. Opt into typed fields, paste validation and migration previews.
- Create a revisioned workbook, apply edits and inspect changes. Preview structural edits, undo and redo them, and protect writes with host rules.
- Calculate supported expressions, trace dependencies and inspect optional collaboration or agent proposals. Format cells, filter tables and build local pivot summaries.
- Use browser-independent presenters for selection, drafts and commands in custom editors.

### Changed

- Formula parsing, highlighting, copying, calculation and dependency queries are also available directly from `@dattum/formulas`. Existing imports from core still work.
- Local checkout users should import from `@dattum/core` and update related workspaces together. The public package includes the Apache-2.0 license and notice.

### Fixed

- Read cell coordinates and formula values once so JavaScript getters cannot change what the editor stores or looks up after validation.
- Dependency watches keep the same path through tied references after an edit, so changing only a constant no longer reports a removed and re-added dependency.
