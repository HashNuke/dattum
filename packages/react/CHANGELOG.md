# @dattum/react

## Unreleased

### Added

- Pass `options.visibility` to `SheetStrip` to offer Hide and Show through the All sheets button. Share the commands with a menu on the same presenter.
- Use `SheetStrip` with workbooks that have hidden sheets. The tabs and the searchable All sheets list show only visible worksheets and keep selection aligned when hidden sheets occur between tabs.

## 0.0.1 - 2026-12-27

### Added

- Embed a spreadsheet, a record grid or a workbook sheet in React 18 or 19.
- Compose a custom view from a provider, hooks and grids. Reuse an existing presenter to preserve edit targets through sorting and show validation feedback.

### Changed

- Local checkout users should import `DattumProvider` from `@dattum/react` and the matching stylesheet from `@dattum/dom`.
