# @dattum/dom

## Unreleased

### Added

- Pass the same visibility commands to `bindSheetStrip` and your View menu. Open All sheets to hide the active sheet or open the separate Hidden sheets picker.
- Pair `chooseHiddenSheet` with the core visibility commands. Search ordinary hidden sheets, use Page Up and Page Down to move through results, and cancel with Escape or a host abort signal.
- Use `bindSheetStrip` with workbooks that have hidden sheets. The tabs and the searchable All sheets list show only visible worksheets and keep selection aligned when hidden sheets occur between tabs.

### Fixed

- Opening a long menu with Arrow Up keeps the focused final command on screen, even on a short landscape display.
- Losing pointer capture on a detached worksheet stops the previous drag. Reattaching the grid no longer extends a stale selection. Switching sheets also cancels a pending resize.

## 0.0.1 - 2026-12-27

### Added

- Mount a spreadsheet, record grid or editable worksheet from JavaScript. Bind a host-owned presenter or use a ready-made view.
- Edit in place, enter multi-line values and highlight references while typing. Resize rows and columns. Select, paste and copy ranges.
- Configure menus, the toolbar and the optional name box. Offer sheet tabs and format controls. For destructive merges, connect your dialog through `reviewedMerge` from core.

### Changed

- Local checkout users should import styles from `@dattum/dom` and migrate CSS classes, data attributes and custom events to the `dattum` prefix.
