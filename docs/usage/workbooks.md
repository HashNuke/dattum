# Local XLSX workbooks

## Open a file in Spreadsheet

1. On Sales, enter 4 in C2. The total in E10 becomes $99.00.
2. Choose **File → Open XLSX**. For an example, use the synthetic [stock.xlsx](../../packages/xlsx/fixtures/stock.xlsx). Select Orders and double-click B2. Enter 17. Undo takes you back to 5 and Redo restores 17. C2 keeps its original formula and saved result. Imported formulas are read-only and the playground does not recalculate them.
3. Choose **Review import** or **File → Import details and downloads**. Read the warnings. Download the original for an exact copy of the input. To include edits, choose the data-only option if available, review what will be omitted and confirm. Open the copy to check B2. Its formula results may be missing until a spreadsheet application recalculates them.
4. Choose **File → Switch to Sales workbook**. E10 is still $99.00. Return to the import through **File**. Choose **Close workbook** to discard its local edits and release the document.

The file stays on this device. The app loads its optional XLSX worker code over the network when needed. After it loads, opening and downloading files work offline in the current tab. The browser must allow blob workers. Cancel a slow open from the status message. A newer open, a workbook switch or closing the active document also cancels it. Closing the system picker without choosing a file leaves the previous request alone. If you start editing during a read, the new file waits in **File**. Leave an open tool to use **Switch workbook**.

Each open import retains its original bytes (up to 32 MiB), parsed sheets and edit history in memory. Close unused files. A reload clears all local sessions. Imports use a scrolling window, with direct address entry, resize handles, worksheet tabs, history and copy commands. Adjust a heading edge with the pointer or focus its handle and use the arrow keys. Home resets the size. These view changes stay local. The initial density for each sheet follows the screen size when first displayed. On exceptionally large displays the scroll area stops growing to keep the mounted window within 10,000 cells. All addresses remain reachable. The authoring toolbar, formula entry and formatted download belong to Sales and new workbooks.

## Inspect the file in the focused example

In **Open an XLSX file**, wait for **Ready for offline use**, choose **Open XLSX**, and select `packages/xlsx/fixtures/stock.xlsx`. File processing stays on this device. The playground loads the optional worker code before enabling the picker. It needs permission to start blob workers. Reloading the site itself may require a connection.

Double-click a cell or press F2 to edit in place. The value bar shares the same draft. Press Enter to apply or Escape to cancel. In text cells, Shift+Enter adds another line. Clicking another cell commits a valid draft. If validation fails, correct the draft or press Escape. Finish or cancel the draft before switching sheets or jumping to another cell. Formula and error cells are read-only. Numbers require a finite decimal, booleans accept TRUE or FALSE, and clearing removes the stored value. A new cell receives literal text, even when it begins with an equals sign. **Undo** restores the last committed workbook edit across sheets.

**Download original** returns the unchanged input bytes. **Download data-only copy** requires confirmation and writes a new file from the current revision. Preserve the original separately. The data-only file omits formatting, document metadata, drawings and formula caches. Unsupported features can block the copy. A cancelled or failed import leaves the existing workbook open.

## Identify a workbook's XML dialect

1. Open [dialect-strict.xlsx](../../packages/xlsx/fixtures/dialect-strict.xlsx) through **File → Open XLSX**. On Orders, A1 says Coffee, B1 contains 5 and E1 displays 12.50%.
2. Choose **Review import**. The report shows **XLSX Strict** and **Edition unknown**. Expand **4 source parts** to see where the reader found the workbook, sheet, styles and text. The focused example shows the same report above its downloads.
3. Close the report. Edit B1 to 14. Undo restores 5. Redo brings back 14. C1 changes from 10 to **Stale** after editing and stays stale through undo and redo. The original source includes the cached 10.
4. Reopen **Review import**. **Download original** returns the unchanged Strict input. Review the conversion notice for **Download data-only copy**. This creates a Transitional file without styles or formula caches. Close the report. Use **File → Open XLSX** to open the copy and inspect B1, C1 and the two literal URLs on row 2.
5. Compare the [Transitional example](../../packages/xlsx/fixtures/dialect-transitional.xlsx). Its source label changes. It contains the same values and number format.

The observed dialect comes from the relationship to the workbook and the XML namespaces of the parts read. The display also tells you whether the workbook explicitly declares its conformance class. If a Strict workbook omits that declaration, the reader warns about the Transitional default. A label alone cannot establish standards compliance, a particular edition or support for every part.

### Read the observation in a host

```ts
import { importXlsx, inputLimit } from "@dattam/xlsx";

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

A conflicting declaration or mixed workbook namespace raises `XlsxError` with code `conflict`. Unsupported constructs such as ISO date cells (`t="d"`), disabled date compatibility, hidden rows or unsupported compatibility directives can stop the import. The reader does not interpret Strict tables or pivot reports as editable objects. Opening ordinary worksheets with cached values does not imply that charts, embedded content or extensions can be saved.

## Compatibility evidence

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

### Single-range SUM

The reader and writer recognize a local SUM over one finite rectangle, for example `SUM(A1:A2)` or `SUM($A$2:A1)`. The source can use either case, mixed anchors and reversed endpoints. It must fit within A1 through XFD1048576. The writer preserves that text, omits saved results and requests recalculation on open. Spaces inside the expression, sheet qualifiers, full columns, multiple arguments and nested calls are outside this interchange subset. A locally valid formula such as `IF(A1,1,0)` can still block a download. Correct or undo the indicated cell and try again.

The independent `calc-sum.xlsx` fixture contains three formulas saved by LibreOffice Calc 26.2.7.3. The reader retained their sources and cached results of 5. In the other direction, Calc reopened an AutoSum download from the playground. It calculated both `SUM(A1:A2)` and `SUM($A$2:A1)` as 6, then as 12 after changing A2 from 4 to 10.

### Import and test limits

The importer enforces limits including 32 MiB compressed, 128 MiB expanded total, 96 MiB per part, 4,096 ZIP entries, 65,536 relationships, 128 sheets and one million cell records. Other limits apply to XML, strings and compression ratios. Hidden sheets and hidden rows or columns, linked content and encrypted files can prevent import.

Run `npm test -- packages/xlsx` for fixture tests. For the offline browser walkthrough, install Chromium with `npx playwright install chromium` or point `DATTAM_CHROMIUM` at its executable, then run `npm run test:xlsx`. Set `DATTAM_COPY` to an output path to retain the edited file for independent verification.

The main worksheet walkthrough downloads the edited stock example. LibreOffice Calc opened the data-only copy without a repair prompt, calculated C2 as 34 and changed it to 38 when B2 became 19. These results apply to the tested fixture.

The browser check also opens `typed-calc.xlsx`, authored in Calc 26.2.7.3, and inspects text, a number, a formula and its cached result by address. When Calc re-saved the separate Dattam export, it converted false and the error to formulas and dropped the empty text cell. The re-saved file is a different artifact from the Dattam download.

Use **Go to cell** to jump to a distant address, for example AZ50000. **Developer details** shows the rendered range and mounted cell count. Scrolling moves the window without changing the selection. The value bar keeps literal line breaks and the grid displays a ↵ marker for each one.

## Inspect formula source

From **Open an XLSX file**, return to the sample if a workbook is already open.
Choose **Open formula sample** and select **Orders**. Use **Go to cell**
to compare C2 (cached 10), D2 (missing cache), E2 (unsupported function)
and F2 (literal text beginning with an equals sign). Change B2 and revisit
C2. The original cached result is now labeled stale. The original file
remains available. This fixture blocks data-only export.

```js
import { inspectExpression, readStoredCell } from "@dattam/core";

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
