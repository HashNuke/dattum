# Local XLSX workbooks

## Open a file in Spreadsheet

1. On Sales, enter 4 in C2. The total in E10 becomes $99.00.
2. Choose **File → Open XLSX**. For an example, use the synthetic [stock.xlsx](../../packages/xlsx/fixtures/stock.xlsx). Select Orders and double-click B2. Enter 17. Undo takes you back to 5 and Redo restores 17. C2 keeps its original formula and saved result. Imported formulas are read-only and the playground does not recalculate them.
3. Choose **Review import** or **File → Import details and downloads**. Read the warnings. Download the original for an exact copy of the input. For this example, choose the data-only option if available, review what will be omitted and confirm. Some files also offer an [edited copy that keeps formatting](#keep-formatting-when-editing-imported-values). Open the copy to check B2. Its formula results may be missing until a spreadsheet application recalculates them.
4. Choose **File → Switch to Sales workbook**. E10 is still $99.00. Return to the import through **File**. Choose **Close workbook** to discard its local edits and release the document.

The file stays on this device. The app loads its optional XLSX worker code over the network when needed. After it loads, opening and downloading files work offline in the current tab. The browser must allow blob workers. Cancel a slow open from the status message. A newer open, a workbook switch or closing the active document also cancels it. Closing the system picker without choosing a file leaves the previous request alone. If you start editing during a read, the new file waits in **File**. Leave an open tool to use **Switch workbook**.

Each open import retains its original bytes (up to 32 MiB), parsed sheets and edit history in memory. Close unused files. A reload clears all local sessions. Imports use a scrolling window, with direct address entry, resize handles, worksheet tabs, history and copy commands. Adjust a heading edge with the pointer or focus its handle and use the arrow keys. Home resets the size. These view changes stay local. The initial density for each sheet follows the screen size when first displayed. On exceptionally large displays the scroll area stops growing to keep the mounted window within 10,000 cells. All addresses remain reachable. The authoring toolbar, formula entry and formatted download belong to Sales and new workbooks.

### Return to the original opening sheet

In **Open an XLSX file**, choose **Open saved tab sample**. In Spreadsheet choose **File → Open XLSX** with the [Strict](../../packages/xlsx/fixtures/opening-strict.xlsx), [Transitional](../../packages/xlsx/fixtures/opening-transitional.xlsx) or [LibreOffice Calc](../../packages/xlsx/fixtures/opening-calc.xlsx) example. Catalog opens on Cocoa in A1. Orders is still first in the tab list.

In either synthetic example, select A3 on Catalog. In Spreadsheet you can type `Catalog!A3` in the name box. Switch to Orders and check that A1 shows Coffee. Open **Review import** in Spreadsheet or use the details beside the grid in the file demo. Choose **Go to Catalog**. The cursor returns to A3. This navigation leaves Undo disabled until you make an edit.

Switch back to Orders. Change B1 from 5 to 8. In Spreadsheet reopen **Review import**. Choose **Download data-only copy** and check the sheet name before confirming. Keep the edited workbook open for the next download.

The new copy uses the tab selected when you confirm. In Spreadsheet, keep the review dialog open until the download starts. Closing it cancels preparation. In the file demo you can visit a different sheet while the copy is being prepared. If you start an edit, review and confirm the copy again.

Now choose **Check edited copy**. Review the changes and choose **Download edited copy**. Open the two downloads in turn. The data-only copy opens on Orders and the edited copy opens on Catalog. Orders B1 reads 8 in both. The original still opens on Catalog and its Orders B1 still reads 5.

The edited copy supports a single window with a valid opening position, a valid leftmost tab and simple matching worksheet selections. Extra windows, grouped tabs, panes and zoom settings can prevent a reviewed download. The original remains available.

### Find a cell beyond the saved range

1. In **Open an XLSX file**, choose **Open saved range sample**. In Spreadsheet use **File → Open XLSX** with [the Strict sample](../../packages/xlsx/fixtures/dimensions-strict.xlsx) or [the Transitional sample](../../packages/xlsx/fixtures/dimensions-transitional.xlsx), then choose **Review import**.
2. On Catalog, **Original range** shows a saved range of A1. Cell records extend to F9. Choose **Go to F9** to select Water. The formatted blank at B3 is also outside the saved range. The jump prefers a cell with data. In Spreadsheet it also closes the dialog.
3. Switch to Orders. In Spreadsheet reopen **Review import**. Expand **Original range** and check that both entries say A1:E3. In Spreadsheet choose **Close**.
4. Return to Catalog and change Water to Juice. In Spreadsheet reopen **Review import**. The report still describes the original file. The jump is unavailable after a content edit, including after Undo. **Download original** still contains Water.

A missing saved range is normal. A larger range can reflect formatting. The cell records include explicit blanks and formulas that lack a saved result. An invalid declaration does not hide otherwise readable cells. A declared worksheet range alone never establishes whether a file can be safely rewritten.

Hosts can use [the original range report](../../packages/xlsx/README.md#compare-a-saved-worksheet-range-with-its-cells). Filter by the currently visible sheet before showing any file coordinates.

### Rebuild the saved range in a new copy

1. After changing Water to Juice in the [saved range sample](#find-a-cell-beyond-the-saved-range), choose **Download data-only copy**. In Spreadsheet you can find it under **Review import**. Check the opening sheet and the list of items that will be omitted. Choose **Keep editing** to cancel, or select a format and choose **Confirm download**.
2. Open the downloaded file. In Spreadsheet, close the previous review dialog first, use **File → Open XLSX** and then choose **Review import**. On Catalog, expand **Original range**. Both entries now say A1:F9. There is no jump outside the saved range.
3. In Spreadsheet close the dialog and enter F9 in the name box. In the file demo enter F9 in **Go to cell**. Check that the cell contains Juice.
4. Double-click F9, erase the text and press Enter. Download another data-only copy, then open it. Catalog's range is now A1. The first copy dropped the style on the blank B3, so Cocoa in A1 is the only remaining cell.

These views rebuild ranges when any sheet in an eligible import has a saved declaration, including an invalid one. Hosts can [opt in when creating a fresh file](../../packages/xlsx/README.md#rebuild-worksheet-ranges-in-a-new-copy). Empty sheets omit the range. Choosing **Download original** always keeps the original bytes.

### Keep the saved ranges in an edited copy

1. Download the [Strict sample](../../packages/xlsx/fixtures/exact-ranges-strict.xlsx) or [Transitional sample](../../packages/xlsx/fixtures/exact-ranges-transitional.xlsx). In Spreadsheet choose **File → Open XLSX**. In the file demo choose **Open XLSX**.
2. Catalog opens first. Enter F9 in the name box or **Go to cell**. Double-click Water, replace the entire value with Cocoa and press Enter. Both A1 and F9 now use the same label.
3. In Spreadsheet choose **Review import**. In either view choose **Check edited copy**. Look for **2 saved worksheet ranges kept**. The report also explains that three saved formula results were removed. A spreadsheet app can recalculate them when you open the copy.
4. Choose **Download edited copy**, close the dialog if open, then reopen the download. Catalog still covers A1:F9 and F9 contains Cocoa. Orders still covers A1:E3. The original download from step 1 still contains Water.

An edited copy can keep a saved range only when it matches the cell records exactly. A stale range on another tab can block saving an edit. Choose **Download original** to keep the input intact, or review the losses before [making a new data-only copy](#rebuild-the-saved-range-in-a-new-copy). Undoing all edits leaves no changes to check. It does not validate the input.

### Try a workbook with hidden sheets

1. In **Open an XLSX file**, choose **Open hidden sheets sample**. In Spreadsheet, use **File → Open XLSX** with the [Strict](../../packages/xlsx/fixtures/hidden-links-strict.xlsx) or [Transitional](../../packages/xlsx/fixtures/hidden-links-transitional.xlsx) sample.
2. Catalog opens with a saved value of 21 in C2. The only other tab is Orders. Open **All sheets** and search for Rates. It has no matching tab. Close the picker. Use **Go to cell** in the file demo or the name box in Spreadsheet to visit `Orders!C2`. It shows 12. Entering `Rates!C2` leaves you on Orders because Rates is hidden.
3. Choose **All sheets → Hidden sheets**. In Spreadsheet you can also use **View → Hidden sheets** or **Review import → Hidden sheets**. On a narrow screen, **Review import** is the file icon with a magnifying glass. The file demo also offers **Hidden sheets** in its workbook details.
4. Search for Rates and press Enter. Its tab returns before Orders. If **Import details** is still open, choose **Close**. Select the Rates tab and visit C2. The saved value is 10. Showing a worksheet leaves the saved results unverified. **Undo** hides Rates again and moves the active view to Orders. **Redo** brings Rates back.
5. Review the workbook details. One worksheet remains hidden in this session. The original contains two. The file marks the other worksheet `veryHidden`, so it never appears in this chooser. **Inspect file** shows the part and connection counts. **Download original** gives you the unchanged file with both hidden sheets. Copies with edits are unavailable.
6. Close **Import details** if it is open. Select Orders and edit B2 from 5 to 8. Switch to Catalog. Its C2 now reads **Stale**. The editor cannot verify the saved result after the edit. Choose **Undo** and return to Orders to see 5 again.

You can repeat the workflow with the [LibreOffice sample](../../packages/xlsx/fixtures/hidden-calc.xlsx). It has a single hidden worksheet. In step 2 expect 22 in Catalog C2 and 10 in Orders C2. In step 4 expect the saved result 6 in Rates C2. Showing it leaves zero hidden worksheets in the session. The original still includes hidden data, so the same download restrictions apply.

### Use the saved opening tab in a host

The [Catalog example](../../packages/xlsx/fixtures/opening-strict.xlsx) lists Orders first, but opens on Catalog. The optional `activeSheetId` belongs to the returned workbook. Resolve it before mounting your view. If your host assigns new worksheet IDs, map this one too.

```ts
import { createWorkbookEditor, createWorkbookPresenter } from "@dattum/core";
import { importXlsx } from "@dattum/xlsx";

async function openFile(file: File) {
  const result = await importXlsx(await file.arrayBuffer());
  const presenter = createWorkbookPresenter(
    createWorkbookEditor(result.workbook),
  );
  if (result.activeSheetId !== undefined)
    presenter.activate(result.activeSheetId);
  return { presenter, result };
}
```

Show `result.warnings` and call `presenter.dispose()` when releasing the view. Without an explicit tab the first visible sheet opens. Check `openingIssue` for `invalid` when an unusable position or container causes a fallback, `multiple` for extra windows, or `selection` when the selected tabs conflict with the opening tab. Editing applies to one worksheet at a time. The default import refuses hidden worksheets. A hidden first workbook window always prevents import.

To choose the opening tab of a new file, pass `activeSheetId` with the workbook captured at the same time. This works for data-only copies and formatted exports from newly authored workbooks. Use these options in a build from this checkout or a release containing the new API. Version 0.0.1 predates them.

```ts
import { exportXlsx } from "@dattum/xlsx";

const { presenter, result } = await openFile(file);
try {
  const { book, sheetId } = presenter.getSnapshot();
  const bytes = await exportXlsx(book, {
    mode: "data-only",
    blocked: result.blocked,
    activeSheetId: sheetId,
  });
  // Offer bytes only if this document and revision are still current.
} finally {
  presenter.dispose();
}
```

Omit the option for the default first sheet. An empty, unknown or ambiguous ID fails with `XlsxError` code `invalid`. The ID refers to the current workbook. Its position and file-local number can change on export.

### Include hidden worksheets

Use matching builds of `@dattum/core` and `@dattum/xlsx` from this checkout or a release that includes `visibleSheets` and `includeHiddenSheets`. Version 0.0.1 lacks these APIs.

The optional `includeHiddenSheets` flag preserves both `hidden` and `veryHidden` worksheets. Enable it when your app can limit navigation, explain what the file contains and offer the original bytes separately. Both playground views opt in. Existing calls keep their default refusal.

```ts
import {
  createWorkbookEditor,
  createWorkbookPresenter,
  visibleSheets,
} from "@dattum/core";
import { importXlsx } from "@dattum/xlsx";

async function openWithHiddenSheets(file: File) {
  const original = await file.arrayBuffer();
  const result = await importXlsx(original, { includeHiddenSheets: true });
  const presenter = createWorkbookPresenter(
    createWorkbookEditor(result.workbook),
  );
  if (result.activeSheetId !== undefined)
    presenter.activate(result.activeSheetId);
  const tabs = visibleSheets(result.workbook);
  const hidden = result.workbook.sheets.length - tabs.length;
  return { original, presenter, tabs, hidden, result };
}
```

- Keep the complete workbook in file order. The first tab is position zero. A hidden tab still counts when resolving the saved position. If the file selects a hidden tab, `openingIssue` is `"hidden"` and the presenter starts on the first visible tab. An omitted position uses that same default.
- Display `result.blocked` and `result.warnings` before any download. Explain that **anyone with the original file can read hidden data**. Offer its exact bytes only after a deliberate action. Visible formulas can show names and cached results from hidden cells. A hidden worksheet provides no access control.
- Preserve the workbook for the lifetime of the view and call `presenter.dispose()` on close. Use `book.contentRevision ?? book.revision` to check cache status. A visibility change alone leaves a saved result unverified or stale as before. Subsequent content edits make saved results stale, including after undo. The editor keeps stored report cells when either end of a PivotTable is hidden. It skips reconstructing that report.
- Read `result.workbook.sourceHiddenSheets` for separate `hidden` and `veryHidden` counts in the original file. The field is absent if all sheets were visible. Keep it when storing or restoring a snapshot. Use `visibleSheets(book)` for the current tabs. The original counts never change with edits or history.
- The writers refuse files that originally contained hidden sheets, even if the current worksheet list is entirely visible. Showing every sheet does not make an imported file safe to share as a new copy. Removing sheets can break references and discard data. Keep the original instead.
- An all-hidden workbook, unknown visibility token or hidden row or column prevents import. For files with hidden sheets, active or unrecognized workbook locks and worksheet protection flags also stop import. These checks cover a subset of protection settings.

### Show an ordinarily hidden worksheet

Use matching checkout builds of core and XLSX. The published 0.0.1 packages predate this feature. Begin with the exact result from `importXlsx`. Use `createRestorableXlsx` if you want to offer Show and the file contains at least one ordinarily hidden sheet. For files with hidden sheets, the importer checks the workbook locks and worksheet protection flags described above. If you only need the visible tabs, the example above works without creating this capability.

```ts
import { createWorkbookPresenter } from "@dattum/core";
import { createRestorableXlsx, importXlsx } from "@dattum/xlsx";

const result = await importXlsx(bytes, { includeHiddenSheets: true });
if (result.workbook.sourceHiddenSheets?.hidden) {
  const { editor, visibility } = createRestorableXlsx(result);
  const view = createWorkbookPresenter(editor);
  try {
    if (result.activeSheetId !== undefined) view.activate(result.activeSheetId);
    // When the user requests the list, keep the revision with the choices.
    const { revision } = visibility.getSnapshot();
    const [choice] = visibility.listHidden("Rates");
    if (choice && window.confirm("Show " + choice.label + "?")) {
      visibility.show(revision, choice.id);
      // The restored tab is available. The current view stays on its sheet.
    }
  } finally {
    view.dispose();
  }
}
```

Show restores a tab in its original position. An Undo can hide it again. The session offers no direct Hide action and leaves `veryHidden` sheets out of the list. A visible formula can still contain a reference to one of them.

Keep the exact result in the module instance that opened it. Copies, deserialized snapshots and already used results cannot start another session with Show. Reopen the original bytes for another independent session. Original hidden counts survive Show, and the edited download rules above still apply.

### Export hidden worksheets from a new workbook

1. In **Spreadsheet** (`/spreadsheet/`), select **Sales** and choose **View → Hide sheet**. Inventory becomes active.
2. Choose **File → Download XLSX**. Check the hidden counts, opening sheet and file type. Press Escape to return to the grid without saving.
3. Choose **File → Download Strict XLSX** to request the other vocabulary. Review the same details again. Choose **Download** only when you intend to share all sheets.
4. Open this copy using **File → Open XLSX**. Inventory opens first. Use **View → Hidden sheets** to show Sales. Retain the original authored workbook for later edits.

Use matching checkout builds. The published 0.0.1 packages predate this feature. A new authored workbook can include both `hidden` and `veryHidden` worksheets. The export option defaults to false. **Anyone receiving the file can read all of its sheets.** Disclose both counts, the opening tab, the format and any omitted content before asking the author to confirm. An import with hidden sheets remains ineligible.

```ts
import type { Workbook } from "@dattum/core";
import {
  exportXlsx,
  reviewXlsxExport,
  type XlsxExportReview,
} from "@dattum/xlsx";

export async function offerDownload(
  workbook: Workbook,
  activeSheetId: string,
  signal: AbortSignal,
  confirm: (review: XlsxExportReview, signal: AbortSignal) => Promise<boolean>,
) {
  const options = {
    source: "new",
    includeHiddenSheets: true,
    mode: "formatted",
    dialect: "strict",
    blocked: [],
    activeSheetId,
    signal,
  } as const;

  const review = await reviewXlsxExport(workbook, options);
  if (signal.aborted || !(await confirm(review, signal)) || signal.aborted)
    return;
  const bytes = await exportXlsx(workbook, options);
  if (!signal.aborted) return bytes;
}
```

The review runs in a worker, checks the worksheet list, stored cell budgets and formula syntax, and returns only the visible opening sheet name, dialect, mode and hidden counts. It produces no file. A successful review grants no permission. Handle `XlsxError` on both calls. Unsupported styles, PivotTable details and the final archive size can still prevent export.

- Supply the complete immutable snapshot and a visible sheet ID from it. Leave out `activeSheetId` to open the first visible tab. Both hidden states keep their original positions. Hidden, missing or ambiguous opening choices stop the export.
- Both data-only and formatted downloads require the explicit opt-in for hidden sheets. Both keep supported local formulas, omit saved results and request calculation on open. Data-only drops styles, merges and column widths and cannot write tables. PivotTable generation requires all sheets to be visible.
- Keep the reviewed snapshot and workbook session together. Dismiss a pending confirmation if the author switches tabs. Abort and discard stale results on edits, pending drafts, paste or replacement. Never retry by removing sheets, hiding a warning or switching the export mode.
- To check the sample download, open it in Spreadsheet, choose **View → Hidden sheets**, and show **Sales**. Inventory stays active. Select the restored **Sales** tab and then E2. C2 still contains 2. The import viewer displays `=C2*D2` because the file contains no saved result. A spreadsheet application that recalculates on open should show 9.
- Reopening the downloaded file requires the import opt-in. The original counts then block new and edited copies, even after showing the sheets. Keep the exact original for download. An app that needs further edits should retain the authored workbook separately.

### Recover from an interrupted open

Choose **Cancel import** to keep working in the current workbook. **Dismiss** returns focus to the cell or its editor. If a valid file finishes while you are typing, **Switch workbook** opens it and keeps the previous draft available under **File**. A file that fails to open never joins that menu.

1. Open [stock.xlsx](../../packages/xlsx/fixtures/stock.xlsx). Enter `B100` in the name box. Double-click B100, enter 22 and press Enter. Double-click B100 again, enter 31, press Enter, then undo once. B100 shows 22.
2. Use **File → Open XLSX** with an incomplete download. A message suggests trying a fresh copy. Dismiss it. Redo still restores 31. Undo brings back 22.
3. Open [typed-calc.xlsx](../../packages/xlsx/fixtures/typed-calc.xlsx). Items A1 reads **Café**. Return to **stock.xlsx** using **File**. Your edit remains in B100. **Review import → Download original** still returns the input file without those edits.

If an import is slow, you can start a cell edit while it runs. A cancellation or failed read keeps the draft. The name box and Open XLSX command stay disabled during an edit. Finish with Enter or cancel with Escape before choosing a different file.

The worker has a 60-second default timeout. Loading the file tools and reading the local file happen first. Cancelling during either step stops Dattum waiting for the result. The browser may finish that work in the background.

## Inspect the file in the focused example

In **Open an XLSX file**, wait for **Ready for offline use**, choose **Open XLSX**, and select `packages/xlsx/fixtures/stock.xlsx`. File processing stays on this device. The playground loads the optional worker code before enabling the picker. It needs permission to start blob workers. Reloading the site itself may require a connection.

Double-click a cell or press F2 to edit in place. The value bar shares the same draft. Press Enter to apply or Escape to cancel. In text cells, Shift+Enter adds another line. Clicking another cell commits a valid draft. If validation fails, correct the draft or press Escape. Finish or cancel the draft before switching sheets or jumping to another cell. Formula and error cells are read-only. Numbers require a finite decimal, booleans accept TRUE or FALSE, and clearing removes the stored value. A new cell receives literal text, even when it begins with an equals sign. **Undo** restores the last committed workbook edit across sheets.

**Download original** returns the unchanged input bytes. **Download data-only copy** requires confirmation and writes a new file from the current revision. Preserve the original separately. The data-only file omits formatting, document metadata, drawings and formula caches. Unsupported features can block the copy. A cancelled or failed import leaves the existing workbook open.

## Keep formatting when editing imported values

Try the [Strict Orders sample](../../packages/xlsx/fixtures/metadata-strict.xlsx) through **File → Open XLSX**. You can also choose **Open metadata sample** in the workbook demo.

1. Change B1 from 5 to 8. Press Enter. C1 still has the formula `=B1*2`. Its saved result is stale.
2. In Spreadsheet open **Review import**. Choose **Check edited copy**. This step stays on your device. You can cancel it.
3. Check the summary. In this example one cell changed, two parts were updated and five kept their exact uncompressed contents. The copy keeps the original file location and document IDs. Check for private information before sharing.
4. Choose **Download edited copy**. Open it in a spreadsheet application that recalculates formulas. Expect 16 in C1 and 12.50% in E1 in an English locale. A viewer that relies on saved results can show blanks.
5. In Spreadsheet choose **Close** to return to the grid. The workbook demo keeps these controls beside the grid. Change A2 to `Café & Tea`. In Spreadsheet reopen **Review import**. Check the edited copy again. The summary now includes two cells. The download keeps the new label in A2 and the original format in E1.
6. A1 uses the workbook’s shared string table. In Spreadsheet close the dialog. Change A1 to Tea, return to the review and check again. The copy now contains three edits. The rest of the workbook keeps its original labels.

Try leaving a space at the start of A2. The check explains why the label needs attention. Choose **Go to A2** to return to the cell, remove the space and check again. In a workbook with several sheets, the action includes the sheet number.

The check accepts a limited set of Strict and Transitional files. Keep each existing cell's type. You can replace numbers, booleans and plain text stored directly in the cell (inline) or in the workbook’s shared string table. For a label, enter 1 to 32,767 UTF-16 code units. Internal line breaks are supported. Avoid leading or trailing whitespace and other control characters, including carriage returns and tabs. A literal string remains text even if it starts with `=`. A formula entered through the editor is a different cell type.

Adding a cell, clearing one, editing rich text, changing formulas or changing the layout can prevent this download. Settings such as manual calculation, unsupported parts, alternate cell values, tables or signatures can also prevent it. You can still download the original and review a data-only copy when offered.

A shared label can appear on multiple worksheets. Each cell remains independently editable. The check requires a unique plain entry for each shared label, at least one cell per entry and consistent counters when present. A copy can update stored indexes on another sheet while leaving its visible data unchanged. The review counts the cells and sheets you edited separately from the file parts it rewrites.

When the workbook includes supported formulas, the copy keeps the expressions, removes saved numeric results on all sheets and requests calculation on open. The ZIP is rebuilt in the source dialect. **Download original** is the option for an exact copy of the complete file.

### Change one repeated product name

Choose **Open product sample** in the workbook demo. In Spreadsheet use **File → Open XLSX** with the [Strict](../../packages/xlsx/fixtures/labels-strict.xlsx) or [Transitional](../../packages/xlsx/fixtures/labels-transitional.xlsx) sample.

1. On Orders, change A1 from Coffee to Mocha. A2 still reads Coffee.
2. Select the Catalog tab. In Spreadsheet you can also enter `Catalog!A3` in the name box. A3 still reads Coffee.
3. In Spreadsheet open **Review import**. Choose **Check edited copy** in either view. One cell changed, and the number of shared labels grew from four to five.
4. Choose **Download edited copy**. Open it in an app that recalculates formulas. Check both Coffee cells and the 12.50% display in Orders E1.
5. In Spreadsheet, close **Review import**. Return to Orders in the original document and undo the edit. Replace Tea in A3 with Coffee. In Spreadsheet reopen **Review import**. Choose **Check edited copy** again. One cell changed, the number of labels fell to three, and two references changed in the file. The second reference belongs to Catalog A2, which still reads Water.

### Prepare a reviewed copy in a browser host

Use a build from this checkout or a later release that exports `@dattum/xlsx/preserve`. The published 0.0.1 package predates this entry. Hosts that only read files or build data-only copies can keep their existing imports. Keep each original with its own document. Two files can produce the same cells and carry different private metadata.

```ts
import type { Workbook } from "@dattum/core";
import { preparePreservedXlsx } from "@dattum/xlsx/preserve";

async function checkEdits(
  original: ArrayBuffer,
  committed: Workbook,
  signal: AbortSignal,
) {
  const result = await preparePreservedXlsx(original, committed, { signal });
  if (result.status === "unchanged") return { status: result.status };
  if (result.status === "refused") {
    return {
      status: result.status,
      reason: result.reason,
      textIssue: result.textIssue,
    };
  }
  const { bytes, ...summary } = result;
  return { status: result.status, summary, bytes };
}
```

For an `edit` refusal, `textIssue` can identify the first text problem with a zero-based `sheetIndex`, `row` and `column`. Use `kind` to explain the issue (`empty`, `type`, `length`, `character` or `edgeSpace`). Offer a correction only while the same workbook and revision are active. Other refusals may have no location.

For a shared text edit, `sharedStrings` reports the number of references, entries before and after the edit, cells whose stored indices changed, and whether the table itself changed. One changed label can require several index updates. Use `changedCells` for the number of actual user edits.

Show the ready summary, including `sourceLocation`, `documentIds`, `recalculation` and `removedCaches`. Keep the bytes private until the user confirms. Other retained content can also be sensitive. Start a check only after the current edit is committed. Abort the job and discard any prepared bytes if a draft starts, the revision changes, the user closes the review or the document changes. Recheck the session, job, snapshot and draft immediately before delivery. Release the object URL after the download. See the [review controller](../../apps/playground/src/preserved-copy.ts) for one implementation.

A refusal returns a short reason and no file. An unchanged document also returns no file. Cancellation, the default 60-second timeout, an unreadable workbook or size limits can reject the promise with `XlsxError`. Keep the current edits available for recovery. A successful data-only export and a successful edited-copy check answer different questions. Run the check for the specific download the user chooses.

## Check why two apps show different values

A worksheet can provide several versions of a cell for readers with different capabilities. To see the effect, open the **Open an XLSX file** demo and choose **Open compatibility sample**. You can also load [the Strict sample](../../packages/xlsx/fixtures/alternate-strict.xlsx) in Spreadsheet.

1. Look at Orders B1. Dattum selects 5. LibreOffice Calc 26.2.7.3 used the fallback 37 in this example. Other files and readers can make different choices.
2. Double-click B1, enter 8 and press Enter. The change stays in the current session.
3. In Spreadsheet, choose **Review import**. In the file demo, the details are already on screen. Expand **Compatibility details** in **Source workbook**. This worksheet used one supported version and one fallback across two groups. It skipped three alternatives.
4. A data-only download is unavailable because a new file could lose values intended for another reader. **Download original** keeps all the versions and excludes your edits.

Compatibility details can also show skipped attributes and sections, content read through optional wrappers and extensions omitted from data-only copies. An extension list in the workbook settings alone allows a confirmed data-only copy with a warning. Try [typed-calc.xlsx](../../packages/xlsx/fixtures/typed-calc.xlsx), change Items C2 to 15 and confirm the download. The copy omits the extension list. Other restrictions, such as a package signature marker, can still prevent an edited copy.

### Keep an edit when Office metadata is omitted

In the **Open an XLSX file** demo, choose **Return to sample** if a file is already open. Then choose **Open metadata sample**. In Spreadsheet, use **File → Open XLSX** with the [Strict](../../packages/xlsx/fixtures/metadata-strict.xlsx) or [Transitional](../../packages/xlsx/fixtures/metadata-transitional.xlsx) sample.

1. In Orders, check that B1 is 5, C1 is 10 and E1 displays 12.50%. Change B1 to 8. C1 now shows **Stale** because 10 came from the file.
2. In Spreadsheet, choose **Review import**. Expand **Compatibility details** in either view. The three entries describe workbook settings, formatting and the worksheet. **Download original** keeps the original B1 value and file metadata.
3. Choose **Download data-only copy**. Check the losses, select a dialect and choose **Confirm download**. Opening the new copy gives you 8 in B1 and the formula `=B1*2` in C1 without a saved result. LibreOffice Calc 26.2.7.3 recalculated it to 16 in both sample copies. E1 keeps 0.125 and loses its percentage format.

A data-only copy can omit known row and font metrics, worksheet and view IDs, a workbook revision pointer, an optional file location and the default slicer and timeline style names. Row heights may change. The original keeps those details. For the supported edits in the [Orders example](#keep-formatting-when-editing-imported-values), the reviewed edited copy also retains the approved annotations and style extensions. Extra content in these structures, unknown worksheet attributes, cell metadata, iterative calculation or calculation at displayed precision can prevent a copy. Existing restrictions on signatures, names and formulas still apply.

### Show these decisions in a host

`importXlsx` includes an optional `compatibility` report for affected parts the reader consumed. Its absence gives no information about unread parts. The report lists up to 128 affected parts in archive order. `index` is zero-based and matches the part in `inspectXlsx` for the same bytes. The playground displays the number starting at one.

```ts
import type { XlsxImport } from "@dattum/xlsx";

function reviewImport(result: XlsxImport) {
  const report = result.compatibility;
  return {
    reasons: result.blocked,
    warnings: result.warnings,
    allowConfirmedCopy: result.blocked.length === 0,
    affectedParts: report?.partCount ?? 0,
    truncated: report?.truncated ?? false,
    details: report?.parts.map((part) => ({
      number: part.index + 1,
      choices: part.choices,
      fallbacks: part.fallbacks,
      skipped: part.skippedBranches,
      noVersionSelected: part.noSelection,
    })),
  };
}
```

For a data-only copy, check the complete `blocked` list even when the visible entries all have `blocksCopy: false`. A later part or an independent restriction can prevent the download.

## Choose an XLSX download

On **Sales**, enter 4 in C2. Check that the total in E10 changes to $99.00. Use **File → Download XLSX** for Transitional or **File → Download Strict XLSX** for Strict. Both actions work on **File → New blank workbook** too. They write a new file from the current revision. Reopen the result and choose **Review import** to see its dialect.

The sheet you selected when you chose Download is active on reopening. To try it in a blank workbook, add two sheets with **+** and leave **Sheet 3** selected. Download in either format, then open the file with **File → Open XLSX**. Sheet 3 opens first and Sheet 1 stays at the start of the tab strip. If you change the workbook during the export, check the selected tab and download again.

| Source                                  | Available downloads                                                                                                                                                                                                                                                                                      |
| --------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Sales or a new workbook                 | A formatted file in either dialect for supported cells, number formats, direct appearance, merges and approximate column widths. Both support [named tables](tables.md#workbook-download). For a file containing a native report, use the [PivotTable example](tables.md#export-an-editable-pivottable). |
| An imported workbook                    | The original input, a reviewed edited copy for [eligible changes](#keep-formatting-when-editing-imported-values) in the source dialect, or a separately confirmed data-only copy in a choice of dialects.                                                                                                |
| An import with a blocked data-only copy | Keep the original. **Check edited copy** evaluates its own rules. Changing dialect cannot restore omitted features.                                                                                                                                                                                      |

Dates remain numbers in the original date system. In a data-only copy they lose their display format. For example, 1 March 2024 appears as 45352 in the 1900 system or 43890 in the 1904 system. Formulas retain supported source expressions. Both new-file writers omit cached results and request recalculation on open.

### Choose a target in a host

After a user confirms a data-only copy, pass the blocked reasons through unchanged. An omitted `dialect` selects `"transitional"`. To explicitly keep the observed source dialect, set `dialect: imported.dialect`.

```ts
import { exportXlsx, type XlsxImport, type XlsxDialect } from "@dattum/xlsx";
import type { Workbook } from "@dattum/core";

function confirmedCopy(
  book: Workbook,
  imported: XlsxImport,
  dialect: XlsxDialect,
  signal: AbortSignal,
) {
  return exportXlsx(book, {
    mode: "data-only",
    blocked: imported.blocked,
    dialect,
    signal,
  });
}
```

For a newly authored workbook, use `{ mode: "formatted", source: "new", blocked: [], dialect: "strict" }`. An invalid target or refused permission raises `XlsxError` with code `invalid`. A Strict request for native objects outside the writer's scope raises `unsupported`. The library never retries with a different vocabulary. Retain the original bytes for exact downloads.

## Identify a workbook's XML dialect

1. Open [dialect-strict.xlsx](../../packages/xlsx/fixtures/dialect-strict.xlsx) through **File → Open XLSX**. On Orders, A1 says Coffee, B1 contains 5 and E1 displays 12.50%.
2. Choose **Review import**. The report shows **XLSX Strict** and **Edition unknown**. Expand **4 source parts** to see where the reader found the workbook, sheet, styles and text. The focused example shows the same report above its downloads.
3. Close the report. Edit B1 to 14. Undo restores 5. Redo brings back 14. C1 changes from 10 to **Stale** after editing and stays stale through undo and redo. The original source includes the cached 10.
4. Reopen **Review import**. **Download original** returns the unchanged Strict input. Choose **Download data-only copy**. The default notice explains conversion to Transitional. Select **Strict** and confirm. The copy has two source parts and omits styles and formula caches. Close the report. Use **File → Open XLSX** to open the copy and inspect B1, C1 and the two literal URLs on row 2.
5. Compare the [Transitional example](../../packages/xlsx/fixtures/dialect-transitional.xlsx). Its source label changes. It contains the same values and number format.

The observed dialect comes from the relationship to the workbook and the XML namespaces of the parts read. The display also tells you whether the workbook explicitly declares its conformance class. If a Strict workbook omits that declaration, the reader warns about the Transitional default. A label alone cannot establish standards compliance, a particular edition or support for every part.

### Read the observation in a host

```ts
import { importXlsx, inputLimit } from "@dattum/xlsx";

async function openLocal(file: File, signal: AbortSignal) {
  if (file.size > inputLimit) throw new RangeError("Workbook too large");
  const original = await file.arrayBuffer();
  const result = await importXlsx(original, { signal });
  console.log(result.dialect, result.declaration, result.edition);
  for (const part of result.observedParts) {
    console.log(part.owner, part.id, part.path, part.contentType);
  }
  return { original, result };
}
```

Relationship identifiers are local to the owner. Names identify ZIP entries. Treat names as untrusted text and keep them separate from local paths and network requests. Inspect `warnings` and `blocked` before offering a copy.

A conflicting declaration or mixed workbook namespace raises `XlsxError` with code `conflict`. Unsupported constructs such as ISO date cells (`t="d"`), disabled date compatibility, hidden rows or unsupported compatibility directives can stop the import. The reader recognizes simple tables in either dialect. Open **Review import** and expand the table count to inspect names, ranges and recognized product columns. Treat imported tables as original-only. For a verified local sum, expand **1 PivotTable** to see the original source range, destination and grouping fields. Source edits in this view leave the saved report unchanged. Opening ordinary worksheets with cached values does not imply that charts, embedded content or extensions can be saved.

## Inspect file contents

1. Open [calc-catalog.xlsx](../../packages/xlsx/fixtures/calc-catalog.xlsx). Calc saved the text **View catalog** in A1 with an external link. Dattum shows the text and leaves the link inactive.
2. Choose **Review import → Inspect file**. In the workbook demo, choose **Inspect file** from the sidebar. Both show 11 parts and 8 connections for this example.
3. Choose **Used for cells**, then type `sheet1` in the search box. The detail pane shows the compressed and expanded sizes of the worksheet, its media type and a SHA-256 digest. **External hyperlink omitted** identifies the missing interaction. The destination is absent from the report.
4. Follow the incoming connection to `xl/workbook.xml`. This clears the filter so the new part is visible. Expand **File SHA-256** to identify the entire original.
5. Press Escape to return. On the main sheet, close **Review import** as well. Change B1 to 14, then reopen **Review import**. Download the original and a data-only copy. Only the original keeps the link. Calc recalculates C1 to 28 in the copy.

The inspector reads the original even after an edit. **Used for cells** covers the workbook, sheet, style, shared text, table and pivot parts observed by the current import. A cache can have two incoming relationships. The part list groups both under one path. A table part can be inspected even if its definition cannot be bound. **Package structure** includes the media type list and relationship files. **Other parts** can include themes, properties or reports. **Unlinked** means no path from the package root reached the part. A digest identifies a byte sequence. It cannot establish authorship, signature validity or Excel compatibility.

Files with a package signature marker are restricted to **Download original**. The reader also refuses protected containers, embedded workbooks and external data sources. Cancelling an inspection leaves the workbook, original and undo history intact.

### Check the storage layout before downloading

Some writers use ZIP64 even for small files. The label in **File contents** describes how the original was packed. It stays the same while you edit.

1. In the workbook demo at `/demos/workbooks/`, choose **Open ZIP64 sample**, then **Inspect file**. Expect **ZIP64 (directory and 7 entries)**.
2. Close the inspector and change B1 from 5 to 8. C1 shows **Stale** because the saved result refers to the previous value.
3. Choose **Check edited copy**. The review identifies the cleared formula result and the new ZIP32 archive. Choose **Download edited copy**, then open the downloaded file. Check B1, the 12.50% display in E1 and the **ZIP32** label in **Inspect file**. A calculating spreadsheet app can now recalculate C1 as 16.
4. To see a file with just one extended header, open the [Python streaming sample](../../packages/xlsx/fixtures/zip64/python-stream.xlsx) through **File → Open XLSX** in the spreadsheet at `/spreadsheet/`. Choose **Review import → Inspect file**. Expect **ZIP64 (1 entry)**.

**Download original** keeps every original byte and excludes your edits. An edited copy uses fresh packaging. Both ZIP32 and ZIP64 inputs have the same [local file limits](../development/spreadsheetml.md#scope-and-resource-limits).

### Add an optional inspector to a browser host

Load the inspector entry before going offline. A file with an unreadable package graph can yield a partial inventory. A damaged archive can reject the operation before any parts are available.

Builds with ZIP64 inspection include `report.zip64` on complete and partial inventories. The published 0.0.1 inspector omits this field. Check for its presence before accessing it. `directory` tells you whether the archive uses a ZIP64 version 1 end record. `entries` counts ZIP entries that used an extended value, including any directory entries. A file can use either mechanism independently. A streaming writer might use an extended header on just one worksheet. These facts describe the input container. They do not determine the XML dialect or which worksheet features can be edited.

```ts
import { inspectXlsx, XlsxError } from "@dattum/xlsx/inspect";

async function listSheets(file: File, signal: AbortSignal) {
  try {
    const report = await inspectXlsx(await file.arrayBuffer(), { signal });
    if (report.status === "partial") throw Error(report.issue?.error);
    return report.parts
      .filter((part) => part.role === "worksheet" && part.reachable)
      .map((part) => ({
        name: part.name,
        bytes: part.bytes,
        count: report.connectionCount(part.index, "outgoing"),
        firstPage: report.connections(part.index, "outgoing", 0, 20),
      }));
  } catch (error) {
    if (error instanceof XlsxError && error.code === "cancelled") return [];
    throw error;
  }
}
```

Connection pages hold up to 40 entries. Pass `"package"` for the root or a zero-based index from the same report. A target of `"external"` has no destination to follow. Treat file names and IDs as untrusted text. Always render them as text and keep them separate from URL and file APIs.

The inspector checks the package graph independently of the worksheet reader. A complete graph can contain features that prevent opening a sheet. Match a report to the same original buffer before joining it with `observedParts`. Keep the import's blocked reasons attached to any request for a data-only export.

## Compatibility evidence

Use **Benchmarks → Excel compatibility** at `/demos/benchmarks/#excel` to explore the [external Excel reference set](../development/compatibility-tests.md). Select a suite to see how many workbook files and eligible formula cases it contributes. The reference inventory is separate from results for any file you open.

These observations are limited to the named fixtures and operations. No claim of full XLSX conformance or desktop Excel verification is made. ODS, XLS and macro-enabled workbooks are outside this adapter.

| Feature            | Evidence                                                                                                                                                                            | Limits                                                                                                                                                                                                                                                                 |
| ------------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Workbook structure | Open, edit and reopen Stock and Orders with a third empty sheet in stock.xlsx                                                                                                       | Transitional vocabulary, conventional package paths. No Strict profile verification                                                                                                                                                                                    |
| Typed cells        | Fixture tests cover zero, false, Unicode, leading zeros, sparse blanks, empty strings, literal =text and an error                                                                   | Rich text becomes plain text. Unsupported date formats fall back to serial numbers                                                                                                                                                                                     |
| Formulas           | Import source and optional cached result. Export B2*2 and B2+1 without caches. LibreOffice Calc 26.2.7.3 calculated 34 and 18 after B2 became 17                                    | The file viewer reads caches. See [local calculation](formulas.md) for explicit recalculation. Export accepts limited arithmetic with uppercase A1 references and decimal constants, plus the single-range SUM described below. Shared and array formulas are rejected |
| Independent checks | openpyxl 3.1.5 read the edited values and formula sources. Seven XML parts of the edited fixture passed the applicable ECMA-376 fifth edition Transitional and packaging XSD checks | No assurance for other files, application versions, feature combinations or visual fidelity                                                                                                                                                                            |
| LibreOffice input  | calc.xlsx, written by Calc 26.2.7.3, yielded the two expected shared strings                                                                                                        | This fixture tests XLSX only                                                                                                                                                                                                                                           |

### Compare declarations

In the focused example, open **Developer details → Fixture verification**. The result belongs to a past check of `edited-output.xlsx`. Your local file stays separate.

1. Choose **ST_CellType** under **Schema declaration**. Switch **Validation target** from Transitional to Strict. The Strict list adds the date value `d`. Matching names can have different allowed values.
2. Select **CT_LegacyDrawing**. Strict has no such declaration. Switch back to Transitional to inspect its required relationship attribute.
3. Select **CT_Cell** to see how the type attribute `t` defaults to `n`. Open **Source archives** for the editions and checksums. Selecting ISO 2026 hides the ECMA examples because that source is unavailable here.

The list shows eight examples. It does not count supported spreadsheet features. Developers can [reproduce the full inventory](../development/spreadsheetml.md) offline.

### Trace a compatibility rule

[Open a workbook in the focused example](#inspect-the-file-in-the-focused-example). Expand **Developer details → Fixture verification**. Choose either ECMA-376 target and expand **Standard clauses**. These controls work offline after the example is ready.

1. Keep **3 · Markup compatibility** selected. Choose **9.4** and **MCE-050**. Under **Paired reader examples**, compare a requirement on an active branch with one on a discarded branch. The command runs those examples in a local checkout. It does not validate the open file.
2. Choose **8**. Change the validation target between Strict and Transitional to see the worksheet extension declaration in each vocabulary.
3. Choose **A.2.7** to see how an informative illustration differs from a requirement. **PDF identity** shows the exact source and its checksum.

These entries explain how to read the standard. Opening this panel leaves your file unchanged and performs no conformance check on it.

### Single-range SUM

The reader and writer recognize a local SUM over one finite rectangle, for example `SUM(A1:A2)` or `SUM($A$2:A1)`. The source can use either case, mixed anchors and reversed endpoints. It must fit within A1 through XFD1048576. The writer preserves that text, omits saved results and requests recalculation on open. Spaces inside the expression, sheet qualifiers, full columns, multiple arguments and nested calls are outside this interchange subset. A locally valid formula such as `IF(A1,1,0)` can still block a download. Correct or undo the indicated cell and try again.

The independent `calc-sum.xlsx` fixture contains three formulas saved by LibreOffice Calc 26.2.7.3. The reader retained their sources and cached results of 5. In the other direction, Calc reopened an AutoSum download from the playground. It calculated both `SUM(A1:A2)` and `SUM($A$2:A1)` as 6, then as 12 after changing A2 from 4 to 10.

### Import and test limits

The importer enforces limits including 32 MiB compressed, 128 MiB expanded total, 96 MiB per part, 4,096 ZIP entries, 65,536 relationships, 128 sheets and one million cell records. Other limits apply to XML, strings and compression ratios. Hidden sheets and hidden rows or columns, linked content and encrypted files can prevent import.

Run `npm test -- packages/xlsx` for fixture tests. For the offline browser walkthrough, install Chromium with `npx playwright install chromium` or point `DATTUM_CHROMIUM` at its executable, then run `npm run test:xlsx`. Set `DATTUM_COPY` to an output path to retain the edited file for independent verification.

The main worksheet walkthrough downloads the edited stock example. LibreOffice Calc opened the data-only copy without a repair prompt, calculated C2 as 34 and changed it to 38 when B2 became 19. These results apply to the tested fixture.

The browser check also opens `typed-calc.xlsx`, authored in Calc 26.2.7.3, and inspects text, a number, a formula and its cached result by address. When Calc re-saved the separate Dattum export, it converted false and the error to formulas and dropped the empty text cell. The re-saved file is a different artifact from the Dattum download.

Use **Go to cell** to jump to a distant address, for example AZ50000. **Developer details** shows the rendered range and mounted cell count. Scrolling moves the window without changing the selection. The value bar keeps literal line breaks and the grid displays a ↵ marker for each one.

## Inspect formula source

From **Open an XLSX file**, return to the sample if a workbook is already open.
Choose **Open formula sample** and select **Orders**. Use **Go to cell**
to compare C2 (cached 10), D2 (missing cache), E2 (unsupported function)
and F2 (literal text beginning with an equals sign). Change B2 and revisit
C2. The original cached result is now labeled stale. The original file
remains available. This fixture blocks data-only export.

```js
import { inspectExpression, readStoredCell } from "@dattum/core";

const stored = readStoredCell(sheet, { row: 1, column: 2 });
const info = inspectExpression(stored, workbook.revision);
if (info.kind === "formula") {
  const { source, references } = info.expression;
  const tokens = references.map((ref) => source.slice(ref.start, ref.end));
}
```

Source excludes the initial equals sign. Reference offsets count UTF-16
code units and exclude the ending offset. A quoted sheet name is decoded
separately. Whole rows and columns use an omitted coordinate. A cached
result is unverified at import and conservatively stale after any commit.
A successful parse does not establish a correct result or export support.
Shared and array formula groups are rejected on import.
