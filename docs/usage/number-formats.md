# Display numeric cells

In the playground, open **Formatting**. A2 shows 12.5% and the edit field
contains 0.125. Drag across a range, select a code and try undo. Switch the
date system to reset the sample. The final populated row demonstrates literal
text such as `15%`. Type numeric values directly. Dates, currency symbols,
group separators and percent signs do not trigger special parsing.

```ts
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattam/core";

const editor = createSpreadsheet({
  workbook: createWorkbook([
    { id: "s", name: "Sales", cells: [{ row: 0, column: 0, value: 0.125 }] },
  ]),
});
editor.applyFormats(0, [
  {
    sheetId: "s",
    row: 0,
    column: 0,
    rows: 50000,
    columns: 1,
    code: "0.0%",
  },
]);
const view = createWorkbookPresenter(editor);
view.formatters.configure("de-DE");
console.log(view.project(1, 1).rows[0].cells[0].text);
view.dispose();
```

Use `numberFormats` to populate a picker. The list includes General, fixed
two-decimal numbers with optional grouping, percentages with zero through two
decimals, two-decimal USD, yyyy-mm-dd and hh:mm:ss. Unsupported codes throw
before the revision changes. Use General to clear a range. Blank cells can
carry a format. Later rectangles take precedence. The limit is 1,024 stored
rectangles and 1,024 per call. Fully covered patches are removed.

`formatNumber` uses en-US by default. Numeric display uses Intl and may differ
from a desktop spreadsheet. Date and time codes use UTC serial arithmetic.
Day zero in the 1900 system displays 1900-01-00 and day 60 displays 1900-02-29.
The 1904 system starts at 1904-01-01. Dates use the integer day. Times round
to seconds and wrap at midnight, subject to floating-point rounding near ties.
Negative dates and times and days after 9999-12-31 display five hashes.

The presenter keeps raw values for editing, sorting and raw copy. Display
copy includes numeric formats and [local JavaScript overrides](formatters.md).
Formula caches are unverified on import. After a revision, numeric caches
display Stale and overrides receive undefined for that cache. Hosts can
supply current calculation results through a callback.

Validators receive the proposed format ranges as a third argument on a
format change. Check these even when the value change list is empty.
Change subscribers receive `formatting.previous` and `formatting.value`.
The dirty tracker exposes a separate `formatting` flag. Its cell count
covers value changes only. Inserting before a rectangle shifts it. Inserting
inside expands it. A reference policy that only authorizes cells cannot
authorize moving a styled area, so that insertion is blocked.

Data-only XLSX export discards formats. Keep the original file for unchanged
downloads. The playground benchmark measures a shared rectangular update,
synchronous mount, 13 one-row window steps and 13 jumps to the next animation
frame. It excludes fixture setup, memory use and OS input latency.
