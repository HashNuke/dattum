# @dattum/xlsx

Read, inspect and write selected XLSX features locally in a browser. Jobs run in dedicated workers and require permission to start workers from blob URLs. The package does not upload documents or fetch external targets.

```sh
npm install @dattum/xlsx
```

## Open a file and offer a data-only copy

Pass a browser `File` from a file picker to this ESM function. It keeps the original file available and passes all blocking reasons to the writer.

```js
import { importXlsx, exportXlsx } from "@dattum/xlsx";

export async function makeCopy(file) {
  const opened = await importXlsx(await file.arrayBuffer());
  if (opened.blocked.length) {
    throw new Error(opened.blocked.join("\n"));
  }
  const message = [
    ...opened.warnings,
    "The copy drops formatting. Create a new data-only file?",
  ].join("\n");
  if (!window.confirm(message)) return;
  const bytes = await exportXlsx(opened.workbook, {
    mode: "data-only",
    dialect: opened.dialect,
    blocked: opened.blocked,
  });
  return new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
```

Handle rejections in your UI and allow the user to keep the original. Pass an `AbortSignal` as `signal` or set `timeoutMs` in the options to control a job. Import `inspectXlsx` from `@dattum/xlsx/inspect` to examine the package inventory separately. A readable inventory does not guarantee a successful import.

## Open on a particular worksheet

In a build that includes opening tabs, `importXlsx` returns the optional `activeSheetId` for the first workbook window. Use it with that workbook's presenter before showing the grid. Without an explicit target, open the first visible sheet. Show the warnings if `openingIssue` is present.

To select a sheet in a new data-only or formatted file, pass the worksheet ID as `activeSheetId` to `exportXlsx`. Use the same snapshot for the workbook and the ID. Omit the option for the previous writer behavior. A reviewed copy keeps the original tab even if you have switched sheets. Grouped selections, multiple windows and richer view settings can prevent a reviewed copy.

## Compare a saved worksheet range with its cells

Use a checkout build or a release that includes `sheetDimensions`. The 0.0.1 release predates these reports. A file can declare a range of A1 yet store content at F9. The reader retains the cell. The declaration controls neither loading nor the size of the editor.

```ts
import type { XlsxImport } from "@dattum/xlsx";
import { visibleSheets } from "@dattum/core";

export function originalRange(result: XlsxImport, activeId: string) {
  if (!visibleSheets(result.workbook).some((s) => s.id === activeId)) return;
  return result.sheetDimensions?.find((item) => item.sheetId === activeId);
}
```

- A missing report means the adapter supplied no evidence. The native reader returns one report per worksheet in file order. **Hosts receive coordinates for hidden sheets too.** Recheck visibility in the current workbook before rendering any details.
- A valid `declaration` contains a local A1 reference. An absent declaration and an invalid one have separate statuses. Invalid text is omitted.
- `cellRecords` gives the bounds of explicit cell records, including formatted blanks and formulas without a cached result. It is null if there are no records. Formatting may extend outside this rectangle.
- `outside` points to the first content cell outside the declaration, falling back to an explicit blank. The original coordinates never move with later edits. Only navigate when the sheet and coordinates still match the active document.

## Rebuild worksheet ranges in a new copy

Use a build with `includeSheetDimensions` to save a range calculated from what the writer actually exports. This option is off by default. It applies to both Strict and Transitional files and to both formatted and data-only copies. The original worksheet report is never copied into the output.

```ts
import { exportXlsx, type XlsxImport } from "@dattum/xlsx";

export function dataCopy(file: XlsxImport, signal: AbortSignal) {
  return exportXlsx(file.workbook, {
    mode: "data-only",
    dialect: file.dialect,
    blocked: file.blocked,
    activeSheetId: file.activeSheetId,
    includeSheetDimensions: true,
    signal,
  });
}
```

A worksheet with data in B9 and F2 gets the rectangle `B2:F9`. A single cell gets its own address. The writer counts a formula without a cached result and a blank with an explicit cell style. It omits the optional range on empty sheets or when a merge or a style covering an entire row or column makes the used area uncertain. A data-only copy drops formatting and merges first, so it can have a different range.

Supply the option as an own enumerable boolean. If you call `reviewXlsxExport`, pass the same options to the review and the export. A review builds no XML. The option never enables a blocked export, authorizes hidden content or changes `preparePreservedXlsx`.

## Read hidden worksheets

Use matching builds of `@dattum/core` and `@dattum/xlsx` from this checkout or a release that includes `visibleSheets` and `includeHiddenSheets`. Version 0.0.1 lacks these APIs.

By default, `importXlsx(bytes)` refuses files with hidden sheets. To retain them, use `importXlsx(bytes, { includeHiddenSheets: true })`. Supply the option as an own enumerable data property. A getter, inherited option or non-enumerable flag is rejected before loading. Build tabs from `visibleSheets(result.workbook)` or `worksheetTabs(presenter.getSnapshot())` in `@dattum/core`. Keep the complete workbook for references. A hidden opening tab sets `openingIssue` to `"hidden"`. The presenter starts on the first visible sheet.

Warn before sharing the original. It still contains all hidden data, and visible formulas may reveal names or results. Hidden sheets have no access controls. Files opened with hidden sheets cannot be saved as edited, formatted or data-only copies even after showing every sheet. Hidden rows, columns and a hidden first workbook window remain unsupported.

## Save a new workbook with hidden sheets

In this checkout, `exportXlsx` includes hidden and very hidden worksheets only when the caller affirms that the workbook is newly authored and explicitly allows sharing all hidden data. Call `reviewXlsxExport(snapshot, options)` with the proposed settings to check the worksheet list and formulas in a worker. Present the returned `openingSheet`, `mode`, `dialect`, `hidden` and `veryHidden` values before asking the author to confirm. The review produces no file. Every recipient can read every sheet.

```ts
import type { Workbook } from "@dattum/core";
import { exportXlsx } from "@dattum/xlsx";

export function writeApprovedCopy(
  snapshot: Workbook,
  activeSheetId: string | undefined,
  signal: AbortSignal,
) {
  return exportXlsx(snapshot, {
    source: "new",
    mode: "formatted",
    blocked: [],
    includeHiddenSheets: true,
    activeSheetId,
    signal,
  });
}
```

Pass a visible sheet ID from the same snapshot or omit it to open the first visible tab. Use `mode: "data-only"` for values and supported formulas without formatting. Neither mode saves cached formula results. Hidden workbooks cannot rebuild a PivotTable. Keep the full snapshot including `sourceHiddenSheets`. Never reconstruct an imported file as a newly authored workbook to get around download restrictions.

## Prepare a copy that keeps workbook parts

Use a build from this checkout or a release that exports `@dattum/xlsx/preserve`. The published 0.0.1 package predates this entry.

Keep the exact original buffer with its imported document. Call this optional entry after committing edits to existing numbers or booleans. Both inputs are copied for the local worker. Only the `ready` outcome has file bytes.

```js
import { preparePreservedXlsx } from "@dattum/xlsx/preserve";

export async function reviewCopy(original, workbook, signal) {
  const copy = await preparePreservedXlsx(original, workbook, { signal });
  if (copy.status === "unchanged") return "No edits to save";
  if (copy.status === "refused")
    return "Cannot preserve these edits (" + copy.reason + ")";
  return copy;
}
```

Show the changed cell count, removed formula results and retained metadata before offering a separate download. The copy may contain private text, source locations and identifiers from the original file. A different file could yield the same imported cells. The host must keep the original and the edited document together. Abort and discard pending or ready results whenever the document, revision or draft changes.

The worker checks a narrow set of parts, relationships and XML shapes. It keeps unedited part contents and creates a new ZIP. When supported formulas are present, the worker keeps the source expressions, removes saved numeric results across all worksheets and requests calculation on open. Viewers that skip calculation may show blanks. A refusal leaves the original and other export choices intact.

### Keep existing worksheet ranges

A ready result can include a positive `retainedSheetDimensions` count. It means the worker verified the exact saved worksheet range tags and their cell bounds again after writing. A missing count means the file had no saved ranges or the adapter predates this field. Use the count only when `copy.status === "ready"`. An unchanged result skips this check.

Each saved range must use a single uppercase local address such as `B3` or an ordered rectangle such as `A1:F9`. Its bounds must exactly match the physical cells, including formulas that lose their cached results. A row with height but no cell does not extend the area. A missing range stays absent. A stale range, a declared range on an empty sheet, or an unsupported worksheet anywhere in the file prevents a reviewed download.

The supported XML uses one empty worksheet dimension before views, sheet formatting and sheet data. Its only attribute is a literal `ref`. Both an empty tag and an explicit end tag are accepted within 256 UTF-16 code units. Local namespace declarations on the element, entity references and contents between the tags are outside this profile. Use a [fresh data-only copy](#rebuild-worksheet-ranges-in-a-new-copy) if available and the user accepts dropping formatting.

## File boundaries

Support covers a subset of Strict and Transitional SpreadsheetML. Data-only export omits formatting and cached formula results. Newly authored workbooks can export selected styles, merges, tables and one local sum PivotTable in formatted mode. Formula evaluation and file export have different supported subsets.

Keep the original bytes for an unchanged download. Unsupported content can produce warnings or prevent an export. Full Excel fidelity, macros and OpenDocument spreadsheets are outside this release.

## License

Apache-2.0. Copyright 2026 Akash Manohar John. See LICENSE, NOTICE and THIRD_PARTY_NOTICES.
