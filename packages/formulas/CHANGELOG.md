# @dattum/formulas

## 0.0.1 - 2026-12-27

### Added

- Parse formula source, inspect references and highlight a partially typed formula without an editor or browser.
- Copy a formula to another coordinate while respecting absolute rows, absolute columns and sheet names. Inspect imported caches separately from stored source.
- Calculate a static snapshot or follow a live data source. Inspect direct, range and observed dynamic dependencies, and subscribe to changes. The supported functions include SUM, IF and single-cell INDIRECT. Try a calculation on a detached sheet in the sales demo with **Preview formula**.
- Create an immutable in-memory sheet from an iterable of populated cells or supply your own sparse storage through the `FormulaSheet` interface.
- Use `createFormulaReader` for calculated values alone. Bundlers can then omit the dependency inspection tools.
