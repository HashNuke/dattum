# Edit a worksheet range

Select **Paste a range** in the playground. B2 starts selected. Shift-click C3 or
use Shift with the arrow keys. Choose **Preview paste** to review four
numeric changes. Press Escape to cancel or Enter to confirm. Undo and redo
each change all four cells in one revision.

Drag from B2 to D5 with the primary mouse button or pen to select twelve cells.
Shift-click or Shift-arrow extends the range. Touch keeps native panning.

Double-click A2 and press End. While editing text, press Command+Enter on
macOS or Ctrl+Enter on Windows and Linux to insert a line break. Shift+Enter
also works. Type a second line and press Enter. Select A2 again. The range inspector under **Developer details** shows the
stored newline as `\n`. Undo and redo the edit, then reopen A2. Number and
boolean fields stay single-line. Text undo for modified Enter depends on
browser editing command support.

The default stylesheet in `@dattam/dom/style.css` uses Lucide's ChevronDown
for ribbon choices and single-choice record and filter dropdowns. Add the
`dattam-controls` class to a toolbar to opt its native selects into the same
style. The 24 px icon box sits inside the trailing edge and mirrors in
right-to-left fields. Multiple selects, list boxes and forced-color selects
keep the browser's own indicators.

Paste tab-separated plain text directly into the grid to review it. While
editing in the value bar, the browser handles clipboard, selection and text
undo. Use Enter to apply or Escape to cancel. On the grid, use Ctrl or Cmd
with Z to undo, and Ctrl+Y or Cmd+Shift+Z to redo.

## Use the same editor with JavaScript or React

```ts
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattam/core";
import { mountWorksheet } from "@dattam/dom";
import "@dattam/dom/style.css";

const workbook = createWorkbook([
  {
    id: "stock",
    name: "Stock",
    cells: [{ row: 1, column: 1, value: 4 }],
  },
]);
const editor = createSpreadsheet({ workbook });
const presenter = createWorkbookPresenter(editor);
const host = document.getElementById("sheet");
if (!host) throw Error("Missing worksheet host");
const unmount = mountWorksheet(host, { presenter, rows: 10, columns: 5 });

// When the host closes
unmount();
presenter.dispose();
```

With React, pass the same props to the component. It releases the mounted
view on unmount. Dispose the presenter after its last consumer unmounts.

```tsx
import { WorksheetGrid } from "@dattam/react";

<WorksheetGrid presenter={presenter} rows={10} columns={5} />;
```

The window follows the moving endpoint. Choose positive dimensions with at
most 10,000 visible cells. The value bar edits the anchor. Inspect the
presenter's snapshot for the full selection, pending changes and diagnostics.
The default review displays the first eight changes and the total count.

## Review a headless edit

```ts
import { parseAddress, previewPaste } from "@dattam/core";

const preview = previewPaste(editor, {
  transactionId: "inventory-1",
  sheetId: "stock",
  anchor: parseAddress("B2"),
  extent: parseAddress("C3"),
  text: "12\tred\n8\tblue",
});
if (preview.ok) {
  console.log(preview.changes);
  // After approval, or call editor.cancelPreview(preview.previewId)
  const receipt = editor.commit(preview.previewId);
  console.log(receipt.revision);
} else {
  console.warn(preview.error);
}
```

A single-cell selection expands to fit. A larger rectangle must match the
input shape. Use LF or CRLF and at most one optional final newline.
Quotes are literal. Tabs and line breaks always separate cells and rows.
Empty fields clear values. Populated numbers and Booleans require valid
typed text. A blank cell takes literal text, including leading equals signs.
Formula and error destinations reject the entire batch. Input is limited
to 1 MiB UTF-8 and 10,000 cells. General transaction limits also apply.

The session can retain one structural operation of up to 500,000 changes
plus up to 500,000 permission coordinates. Both count toward history eviction.
Otherwise it keeps up to 100 undo and redo entries covering at most 100,000
changed cells in total. The oldest entries expire first. New edits discard
redo. A no-op keeps the revision and history intact.

## Enforce a rule independently of the toolbar

```ts
const release = editor.registerValidator((changes) => {
  const operationIndex = changes.findIndex(
    (c) =>
      c.sheetId === "stock" &&
      c.column === 1 &&
      c.row > 0 &&
      (typeof c.value !== "number" || c.value < 0),
  );
  return operationIndex < 0
    ? []
    : [
        {
          operationIndex,
          field: "value",
          code: "stock",
          message: "Enter nonnegative stock",
        },
      ];
});
// When the rule is no longer needed
release();
```

Rules run synchronously on actual changes, including preview, commit, undo
and redo. A new rule may block history navigation. Validators receive a
frozen batch and the current workbook. Keep them free of editor mutations.
Commands use shared tokens from createCommand. Register handlers on the
editor and release each registration separately. Only install trusted host
code. In **Developer details**, hide **Toolbar** and try the negative programmatic write
with **Stock rule** enabled and disabled. Switch hosts to check the same
state in both views.

## Resize rows and columns

Drag the right edge of a column header or the bottom edge of a row header.
A pixel preview follows the pointer. Release to apply or press Escape to cancel.
Focus a separator and use Left and Right for column width or Up and Down for
row height. Each step is 8 pixels. Home or a double-click restores the default.
Widths range from 60 to 1,000 pixels and heights from 24 to 480 pixels.
Content can increase the actual height of an HTML table row.

The main **Spreadsheet** uses a compact worksheet. At desktop width it starts
with 108 px columns, 24 px rows and a 36 px gutter for one or two digits.
The gutter grows when the visible window needs more digits. A phone or a
coarse pointer gets 28 px rows and a minimum 44 px gutter. Resizing one
column leaves the other columns responsive, even after jumping to a distant
row. Home restores the current density.

To use these dimensions in a DOM or React host, import
`@dattam/dom/compact.css` after `@dattam/dom/style.css` and add
`class="dattam-compact"` to the worksheet's container. Other worksheets
retain the original dimensions. Record tables keep their own label widths.
The optional stylesheet leaves spare space after the last column when the
whole grid fits. Its `--dattam-height` and `--dattam-header` properties
accept pixel lengths. Keep `--dattam-height` at least 24px to match the
minimum row resize size.

Sizes belong to the view. Sorting keeps record heights with their IDs. Resizing
does not edit the data, add undo entries or write workbook dimensions to XLSX.
Try **Benchmarks → Large sheets** to see how many custom dimensions remain
after you jump to the last row and back.

## Sort a worksheet view

In **Paste a range**, open **Sort worksheet rows** below the grid. Click Stock to
see Mirror first. Choose its value, enter 55 in the value bar and press Enter.
Mirror moves to the bottom of the view. **Source order** shows the edited
value at B4. Undo restores 8.

Use `projectWorksheetOrder(presenter.getSnapshot(), area, order)` with a
zero-based rectangular area containing `row`, `column`, `rows`, `columns`
and a boolean `header`. Order takes a source column index and `descending`.
Omit it to restore source order. Pass the returned cell to `presenter.select`
to edit its original address. The projection covers at most 10,000 cells.
Blanks stay last. Mixed types, errors, empty columns and formulas disable
the affected sort key. Worksheet coordinates and formula references stay fixed.

## Copy a selection

On Sales, select F2 and choose **Edit → Copy options**. Choose **Preview copy**.
The displayed value is 12.5%. Change **Copy values** to **Raw values** and
preview again to see 0.125. Select E2 to see the calculated amount. Choose
**Include formula source** to copy its expression. With the default text
prefix you get `'=C2*D2`. Disabling the prefix can cause the receiving
spreadsheet to execute formula-like text. JSON preserves text without a prefix.

You can leave the pane open while moving around. Changing the selection,
worksheet, revision or options clears the preview. Commit or cancel a draft
or paste review before copying. Imported files omit the formula source
option. Their cached results can be unverified, missing or stale.

The pane submits HTML with tab-separated text for plain text targets.
Manual copying from an HTML preview gives you the markup. On a private
HTTP connection your browser may require manual copying. If a browser
permission prompt is pending, the status message names the original
workbook, sheet and range. New pane writes wait for the first operation.
Keyboard or menu copies can still run, and the pending write may finish
after them. Switching workbooks or closing the original leaves a submitted
write in progress. A late result names the original selection.

Select C3 and Shift-click B2. Copy with Ctrl+C or Command+C to get displayed
TSV. Text editors keep native copy. Open **Copy options** and choose CSV,
HTML, TSV or JSON. **Preview copy** leaves the clipboard unchanged.
**Copy selection** requests a write. If the browser denies access, select
the preview and copy it manually. Clearing the preview cannot cancel an
already submitted browser write. Choose raw JSON and **Read preview** to
inspect a second table of parsed values.

```ts
import { copySelection, registerCopyPolicy } from "@dattam/core";

const remove = registerCopyPolicy(
  presenter,
  (cell) => cell.sheetId === "inventory" && !cell.formulas && cell.column < 3,
);
const { text } = copySelection(presenter, {
  format: "csv",
  representation: "display",
  headers: true,
});
// Remove the restriction when disposing the view.
remove();
```

For workbook shortcuts, `copyWorksheetText(presenter)` returns displayed
TSV. Pass `"csv"` as its second argument for CSV. Both omit headers and
formula source. They share the limits and policies of `copySelection`.
Use `copySelection` for JSON, HTML, headers, raw data or source formulas.

All policies must approve every selected cell. Gate hidden fields by field
key or source position. Keep sensitive data out of untrusted clients. This
hook only controls Dattam's selection copy. Formula source requires an
explicit request and a policy that grants it. By default a calculating presenter
copies the live result. Other views use the unverified cache if available.
Numeric caches show `Stale` in display copy after edits. Missing caches
produce empty text.

The default text formats prefix formula-like strings with an apostrophe.
Only set `safe: false` for trusted destinations. CSV and TSV quote fields
containing delimiters, line breaks or quotes and double embedded quotes.
The plain paste parser does not decode quoted multiline fields. HTML escapes
cell text. Raw JSON version 1 distinguishes blank, null, empty string, zero,
false, dates, option IDs, errors and unverified caches. Display JSON stores
strings. Each copy is limited to 10,000 selected cells and 1 MiB of UTF-8.
The DOM grid emits a bubbling `dattam-copy-error` event on failure.

## Resize rows and columns

Drag the right edge of a column heading or the bottom edge of a row heading.
The grid follows the pointer. Release to keep the size, or press Escape to
restore it. With a separator focused, use the matching arrow keys for 8 px
steps. Press Home or double-click the separator to reset. These sizes belong
to the view and leave workbook data and undo history alone.

Custom windowed views using `bindGridResize` can supply `preview(size)` on
each target. Apply provisional sizes to the same geometry used for scrolling.
A cancelled preview receives `undefined` to restore the previous override.
The final `set(size)` replaces the preview. Keep `set(undefined)` for reset.
