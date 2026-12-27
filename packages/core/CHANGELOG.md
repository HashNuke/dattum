# @dattum/core

## Unreleased

### Added

- Edit sheets by coordinates or data grids by stable record ID and field. Opt into typed fields, paste validation and migration previews.
- Create a revisioned workbook, apply edits and inspect changes. Preview structural edits, undo and redo them, and protect writes with host rules.
- Calculate supported expressions, trace dependencies and inspect optional collaboration or agent proposals. Format cells, filter tables and build local pivot summaries.
- Use browser-independent presenters for selection, drafts and commands in custom editors.

### Changed

- Formula parsing, highlighting and copying are also available directly from `@dattum/formulas`. Existing imports from core still work.
- Local checkout users should import from `@dattum/core` and update related workspaces together. The public package includes the Apache-2.0 license and notice.

### Fixed

- Read cell coordinates and formula values once so JavaScript getters cannot change what the editor stores or looks up after validation.
