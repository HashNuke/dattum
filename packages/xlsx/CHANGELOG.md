# @dattum/xlsx

## Unreleased

### Added

- Set `includeSheetDimensions: true` in `exportXlsx` to derive saved worksheet ranges from the cells in a new copy. Existing calls keep omitting ranges. Empty sheets, sheets with merged cells and sheets with whole-row or whole-column styles omit the range when writing that layout.
- Read `XlsxImport.sheetDimensions` to compare each original worksheet's saved range with explicit cell records. Find a cell beyond that range without trusting it to limit what gets loaded.
- Call `reviewXlsxExport` before asking to share a new file. Check formulas in a cancellable worker and show the opening tab, mode, dialect and separate hidden counts without writing a file. Still handle export failures such as unsupported styles and archive size limits.
- Include hidden and very hidden worksheets when saving an authored workbook. After confirmation pass `source: "new"` and `includeHiddenSheets: true` to `exportXlsx` in either mode. The opening tab must be visible. The first visible tab opens by default. Requests to rebuild a PivotTable still require an all-visible workbook.
- Use `createRestorableXlsx(result)` once per original opt-in import to start an editor that can show ordinarily hidden tabs. Reopen the file to start another independent editing session.
- Use `importXlsx(bytes, { includeHiddenSheets: true })` to keep hidden and very hidden worksheets. Build navigation from `visibleSheets` in `@dattum/core`. Read `workbook.sourceHiddenSheets` for the two original counts. The default import still refuses these files. Current writers decline a marked snapshot even after all worksheets are visible. Warn before sharing the original, which contains all hidden data.
- Open the worksheet saved in the first workbook window using `importXlsx` and the optional `activeSheetId`. Use `openingIssue` and the accompanying warning to explain invalid positions, hidden targets, additional windows or grouped selections. A hidden target has `openingIssue: "hidden"` and falls back to the first visible worksheet. A hidden first workbook window now stops the import. To choose the opening sheet of a new data-only or formatted file, pass `activeSheetId` to `exportXlsx`. Omitting it keeps the existing output. Eligible edited copies retain the original opening tab and leftmost tab.
- Use `preparePreservedXlsx` from `@dattum/xlsx/preserve` to check and prepare edits to existing numbers, booleans or plain inline or shared text in a supported Strict or Transitional workbook. Edit repeated labels independently. Keep exact saved worksheet ranges when editing supported values. A ready copy can report their verified count in `retainedSheetDimensions`. A stale declaration or one on an empty sheet prevents a reviewed download. The optional `sharedStrings` summary distinguishes changes in the shared table from worksheet index changes. For some refused text edits, the optional `textIssue` tells you which cell to correct and why. Review retained metadata and removed formula results before offering a download. Existing import, inspection and data-only export calls stay unchanged.
- Open small XLSX files using ZIP64 entry sizes, offsets or single-disk version 1 directory records. Tested inputs include streaming workbooks packaged by Python zipfile and Apache Commons Compress. The optional inspector reports ZIP64 directory use and the number of entries using extended fields. Existing file-size limits still apply.

### Changed

- Open tables, write formatted workbooks and verify supported pivot reports without starting a temporary editor. Pivot verification recalculates trusted source cells and leaves the imported workbook unchanged. Imported table records keep their revision-zero IDs, existing formulas and saved results. No changes are needed in host applications.
- Fresh and edited copies refuse files that originally contained hidden worksheets, even after Show. Clearing the blocked list cannot override the original counts. Fresh exports also refuse hidden worksheets in authored workbooks by default. Keep the original file available for download.

### Fixed

- Check the worksheet list, opening tab, hidden counts, dialect declaration, pivot fields and report endpoints before handing a worker result to the editor. Pass `includeHiddenSheets` as an ordinary option on import and export. Inherited properties and getters cannot grant access.

- Handle unsupported cell values, tables and formatting through the export error code. Cell errors point to an address without exposing a hidden worksheet’s name. Total cell count, combined text length, formatting expansion and archive size limits use the `limit` code.
- New XLSX downloads check the original document revision, ordered worksheet IDs, names, visibility, opening choice, permission, mode and dialect after worker transfer. Use a core workbook snapshot with normal data properties. Inherited or computed worksheet metadata now rejects before transfer.
- Cancelling an import immediately after worker delivery now stops the result from opening.
- A row or column with a hidden flag surrounded by XML whitespace now stops import as unsupported. Earlier readers could display those cells. Unknown spellings also stop the import.

## 0.0.1 - 2026-12-27

### Added

- Read selected Strict and Transitional XLSX features in local browser workers. Inspect package parts and review unsupported content before saving a copy.
- Export supported values and formulas to a new file. Export newly authored formatting, merges, tables and one local sum PivotTable within the supported subset.
- Cancel work or set a timeout. Keep the original file for unchanged downloads and show warnings before a data-only export.

### Changed

- Local checkout users should import from `@dattum/xlsx` and `@dattum/xlsx/inspect`. New pivot reports use the name `DattumPivot`.
- Local pivot exports calculate source values without bundling the dependency inspector into the XLSX worker.
