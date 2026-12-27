# Display numeric cells

Open **Spreadsheet** in the playground. On Sales, F2 and G2 contain a tax
rate and an after-tax total. Choose **F** above the grid, then **Number format (123) →
General**. Every rate shows its raw number. The totals stay the same.
Undo and type 10 in F11. The new entry shows 10.0%. The main spreadsheet
uses [typed entry](worksheet-menus.md#enter-and-format-numbers).

For a separate example with explicit numeric inputs, open **Format percentages**. A2 shows 12.5% and the edit field
contains 0.125. Drag across a range, select a code and try undo. Use **Developer details** to switch the
date system to reset the sample. The final populated row demonstrates literal
text such as `15%`. Type numeric values directly. Dates, currency symbols,
group separators and percent signs do not trigger special parsing.

```ts
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattum/core";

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
inside expands it. A full-height column format stays in place on row
insertion. A full-width row format stays in place on column insertion.
A reference policy that only authorizes cells cannot
authorize moving a styled area, so that insertion is blocked.

Data-only XLSX export discards formats. Keep the original file for unchanged
downloads. The playground benchmark measures a shared rectangular update,
synchronous mount, 13 one-row window steps and 13 jumps to the next animation
frame. It excludes fixture setup, memory use and OS input latency.

## Numeric XLSX copies

For a workbook you created from scratch, use the optional browser worker
to write a fresh package. The host declares its origin. Never pass an
imported workbook as new. Dattum cannot reconstruct all source parts.

```ts
import { exportXlsx } from "@dattum/xlsx";

const bytes = await exportXlsx(editor.getWorkbook(), {
  mode: "formatted",
  source: "new",
  blocked: [],
});
```

The writer uses column spans for defaults covering all 1,048,576 rows
and a row style for each row covering all 16,384 columns. It combines width
and default style in the same column span. A blank row with a default needs
no cell records unless a cell overrides that default.

Dattum applies number and appearance changes independently in edit order.
The XLSX writer resolves differences at the intersections with explicit
cell styles. The reader uses an explicit cell style first, then an enabled
row default (`customFormat`), then the column default. An explicit cell
style index of zero selects the normal style even in a formatted band.
The reader imports supported numeric codes only.

The writer allows 500,000 style positions including overlaps. Each finite
patch counts once per covered cell. A full-height patch counts once per
column, a full-width patch once per row. Each intersection of a styled row
and column counts once more. A separate limit of 1,024 runs covers finite
exceptions, row styles and numeric column spans. Widths alone consume no
runs, but can split a span. Keep large regions uniform to avoid these
limits.

The reader warns if an unknown cell format falls back to General. More than
1,024 runs cause all numeric styles to be dropped with a warning. Built-in
IDs 0, 2, 4, 9 and 10 have explicit mappings. Locale-sensitive short date
14 and arbitrary custom code syntax remain unsupported.

Try the Calc sample `packages/xlsx/fixtures/calc-column.xlsx` in
**Open an XLSX file**. B2 displays 12.5%, B3 overrides the column with
General and shows 0.125, and B4 remains text 007. Overlapping column
definitions are unsupported.

Open `packages/xlsx/fixtures/calc-row.xlsx` to see row defaults. All six
values are 0.125. B2 shows 0.13 because the row overrides column B, B3
shows 12.5%, and C3 overrides its row and shows 0.125.

In the same example, load `packages/xlsx/fixtures/calc-numbers.xlsx`.
LibreOffice Calc 26.2.7.3 created the five input cells. Dattum matched the
en-US displays and raw values for percentage, USD, date, time and decimal.

For the other direction, use **Format percentages → Download formatted XLSX**.
The playground reopens the bytes locally before download. Calc opened the
two unedited sample downloads without interaction. It displayed 12.5%,
$1,234.50 and 12:00:00 and preserved the numeric values. It displayed
1904-01-01 for serial zero in the 1904 file. **Serial 60 in the 1900 file
differs**. Calc showed 1900-02-28 and Dattum showed 1900-02-29. Both retained 60. All six XML parts per sample passed the pinned ECMA-376 fifth edition
Transitional and package schema checks. Desktop Excel remains unverified.

## Visual styles

Pass `appearance` instead of `code` in a range to replace its complete
visual style. Each layer is independent. A numeric patch and an appearance
patch can share one `applyFormats` call. Read the current style using
`appearanceAt(book, {sheetId, row, column})`. Pass `appearance: null` to clear.
Styles support bold, six-digit RGB text, solid fill, a thin border on all sides,
left/center/right alignment and wrapping.

```ts
editor.applyFormats(editor.getChangeRevision(), [
  {
    sheetId: "s",
    row: 0,
    column: 0,
    rows: 50000,
    columns: 1,
    appearance: { bold: true, fill: "#e5f0ff", align: "center", wrap: true },
  },
]);
```

**Format percentages** changes individual attributes on the selection. To preserve
existing properties, editing an already styled area is limited to 1,024
cells in this demo. **Copy style** takes the anchor's appearance and numeric
code. **Paste style** replaces both on the selection, including blanks,
without touching values or the system clipboard. **Clear style** removes
appearance only. Formatted XLSX copies include visual styles.

The benchmark compares one shared style with 32 different fills across
row bands. Metadata bytes count UTF-8 encoded JSON for stored ranges.
The report excludes heap, DOM and undo history memory.

## Merges and widths

In **Format percentages**, open **Cell styles and layout**, drag over A6:B7 and choose **Merge cells**. Choose a stored
width, undo, redo and unmerge. A2:B2 cannot merge because B2 contains data.
Only the upper-left cell may hold a value. Even an empty string in a covered
cell prevents merging.

```ts
editor.applyLayout(editor.getChangeRevision(), [
  { kind: "merge", sheetId: "s", row: 5, column: 0, rows: 2, columns: 2 },
  { kind: "width", sheetId: "s", column: 0, pixels: 220 },
]);
```

Use `mergeAt` and `columnWidthAt` to read stored geometry. To unmerge, pass
`kind: "unmerge"` with any position inside the merge. To clear a stored width,
pass `pixels: null`. Stored widths accept 48–640 integral CSS pixels. A
view-local drag override takes precedence until reset. Each merge spans at most
256 rows and 256 columns. A workbook allows 256 layout entries and 100,000
merged positions. Inserts through merges and writes to covered cells fail.
Clipboard transfer of merged selections is unsupported. Use the presenter's
`formatRange` to style whole merges. Its selection points to the anchor.
Validators receive proposed layout as their fourth argument. A separate
`layout` flag tracks unsaved geometry changes.

## Visual XLSX evidence

The formatted writer includes supported appearances, merges and stored
column widths. It converts pixels to character units assuming a seven-pixel
digit width, rounded down to 1/256 of a character. Widths depend on the
target application's fonts. Drag-only view overrides are local.

In the 1904 example, style blank C6:D6, merge A6:B7, set the stored width of
column A to 220 px and download. The playground checks values locally.
**The reader omits visual styles, merges and widths** and reports this loss.
Inspect the exported layout in a separate application.

LibreOffice Calc 26.2.7.3 opened `packages/xlsx/fixtures/styles.xlsx` without
interaction. C6 and D6 shared bold, centered, wrapped text, a solid fill
and a thin border. Setting them independently to 11 and 22 worked. Calc
recognized A6:B7 and reported column A as 77.61 mm. This confirms a custom
width but does not establish pixel equivalence. All six XML parts passed
the pinned Transitional and packaging schema checks.

## Conditional formatting

### Highlight orders in Spreadsheet

1. On Sales enter 3 in I2 and select C2 through C9.
2. Choose **Format → Conditional formatting**. Enter `=C2>=$I$2`, choose
   the green fill and select **Add rule**. The first matching cell is C4.
   C6, C8 and C9 also turn green.
3. Change I2 to 4. Only C6 stays green. Undo and redo the edit to check
   the other matches. The rule leaves the unit counts unchanged.
4. Choose the pencil for the rule. Set the comparison to `C2>=2` and
   select **Update rule**. It still applies to C2:C9, even if the current
   selection is elsewhere on Sales.
5. Under **Workbook rules**, choose a range to go to its first cell.
   Open the rule with the pencil and choose **Remove rule** to delete
   just that entry. Undo restores it.

The preview shows the top-left cell and its resolved fill. Each row moves
the relative C2 reference down one row. The dollar signs keep I2 fixed.
Rules compare stored values. For a blank operand, the other operand
determines whether blank means zero, false or empty text. Formula and
error operands skip the comparison. A rule can match while an earlier
rule determines the visible fill.

The pane lists up to 32 rules across the workbook, in priority order.
New rules go last. **Stop after a match** skips lower-priority rules on
that cell. Select a different range to start a new draft. A rule on a
different worksheet must be opened on its own sheet for editing.
**Edit → Review changes** reports rule edits as conditional formatting.

### Add a rule from a host

Use a trusted formula-enabled presenter for an authored workbook.
`reviewConditionalFormatting` accepts an optional leading equals sign.
A preview evaluates just the first cell, even for an entire column.

```ts
import { reviewConditionalFormatting } from "@dattum/core";

const review = reviewConditionalFormatting(presenter);
try {
  const plan = review.preview({
    expression: review.anchor + ">=$I$2",
    fill: "#CDF1DC",
    stop: true,
  });
  if (await approveRule(plan.range, plan.outcome)) plan.apply();
} finally {
  review.dispose();
}
```

Pass a member of `review.rules` to `review.preview(draft, member)` for a
specific update or to `review.remove(member)` for removal. Use
`review.goTo(member)` to select its first cell. Rebuild the review after
navigation, a draft or a committed edit. Stale applications throw. A
preview never changes the workbook. Applying a change creates one undo
step.

The review lists only rules on visible worksheets. Its `hiddenRules` count
explains any gaps in rule numbering. Hidden rules retain their original
priority and count towards the workbook limit of 32. Editing or removing a
visible rule keeps rules on other worksheets intact.

### Replace a workbook's rules

In **Format percentages**, select A2 and enable rules. Reverse priority, enable
**Stop after first match**, then change B4 to 2000. The fill changes
as conditions are evaluated against the current stored values. Undo the
change, or clear all rules before exporting.

```ts
editor.setConditions(editor.getChangeRevision(), [
  {
    sheetId: "s",
    row: 1,
    column: 0,
    rows: 3,
    columns: 2,
    expression: "$A2>0.1",
    appearance: { fill: "#C6F3E2" },
    stop: true,
  },
]);
```

This replaces all workbook rules in priority order, up to 32. Each condition
compares one same-sheet A1 reference to another reference or a literal using
`=`, `<>`, `<`, `<=`, `>` or `>=`. Omit the leading equals sign. Relative axes
move from the range origin. Earlier matches win per property. A matching
stop rule suppresses all later rules. Error and formula operands skip the rule.
`conditionalStyle(book, position)` reports the resolved style and zero-based
matching and failed rule indexes. Stored appearance and values remain intact.

Dependents report incomplete coverage with rules. Precedents remain formula-only.
Remove rules from a worksheet before inserting or deleting rows or columns
on that sheet. Both XLSX export modes reject a workbook with any rules.
Imported conditional formatting is omitted with a warning.
