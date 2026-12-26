# Strict record grids

Use a strict grid when each field has a declared type. Omitting `strict`
keeps the existing string grid. Worksheet cells retain their individual
types. Exporting ordinary worksheet values cannot preserve these schema
rules.

```ts
import { createDataGrid, createRecordPresenter } from "@dattam/core";
import { mountRecords } from "@dattam/dom";
import "@dattam/dom/style.css";

const config = {
  strict: true,
  columns: [
    { field: "sku", title: "SKU", type: "text" },
    { field: "stock", title: "Stock", type: "number", min: 0, integer: true },
    { field: "active", title: "Active", type: "boolean" },
    { field: "arrival", title: "Arrival", type: "date", nullable: true },
    {
      field: "status",
      title: "Status",
      type: "singleSelect",
      options: [{ id: "held", label: "On hold" }],
    },
  ],
  rows: [
    {
      id: "p1",
      sku: "0012",
      stock: 2,
      active: false,
      arrival: null,
      status: "held",
    },
  ],
} as const;

const grid = createDataGrid(config);
const result = grid.setField({ id: "p1", field: "stock", value: 10 });
if (!result.ok) console.warn(result.error);
const presenter = createRecordPresenter(grid);
const host = document.getElementById("records");
if (!host) throw Error("Missing records host");
const release = mountRecords(host, presenter);

// On teardown
release();
presenter.dispose();
```

JavaScript callers can omit the TypeScript `as const` assertion. React hosts
can render `<RecordGrid presenter={presenter} />` from `@dattam/react`, or
use `<DataGrid initialConfig={config} />` for a self-contained grid.
Remount to replace initial data. The shared binding renders at most 20
records and 12 columns around the active field. Use arrows to move and
Enter to focus the field editor.

## Values and edits

- Use unique nonempty string record IDs. The field key `id` is reserved.
  Target an edit by ID and field. Sorting preserves those identities.
- A typed write requires the canonical value. Passing a numeric string to
  a number field fails validation. Use `parseField` for explicit text entry.
  It accepts signed decimal fractions and optional exponents. Grouping,
  whitespace, nonfinite results and nonzero values that underflow to zero
  are rejected. Numeric storage uses JavaScript numbers.
- Boolean text accepts TRUE and FALSE without regard to case. Dates are
  calendar strings from 0001-01-01 through 9999-12-31. Selects store option
  IDs. Text entry requires an unambiguous exact match to an ID or label.
- Missing nullable values become null. Use Clear to request null. Empty
  text remains a string when explicitly entered. Empty pasted fields
  request null. Plain TSV uses the same limits as [worksheet paste](ranges.md).
  The full rectangle must fit existing records and fields.
- Use Apply or Enter for text, number and date drafts. Escape cancels.
  Dropdown and checkbox changes commit immediately. A nullable checkbox
  uses its indeterminate state for null. A rejected edit leaves the
  committed snapshot intact.
- Use `grid.apply(revision, writes)` for up to 10,000 canonical writes in one
  operation. Invalid, stale or duplicate targets reject the batch. Undo
  and redo create new revisions. Sort is view-only. Nulls always sort last.

## Review a schema change

Use a separate dynamic schema session if field types can change. Typed
access on this session returns the union of possible field values.

```ts
import { createSchemaSession } from "@dattam/core";

const session = createSchemaSession({
  strict: true,
  columns: [{ field: "qty", title: "Quantity", type: "text" }],
  rows: [{ id: "r1", qty: "10" }],
});
const review = session.previewColumn({
  field: "qty",
  title: "Quantity",
  type: "number",
});
if (review.ok) {
  console.log(review.sample);
  // After approval, or call review.cancel()
  review.commit();
  session.undo();
} else {
  console.warn(review.rejected, review.errors);
}
```

A review checks all records and shows up to five samples or ten errors.
Commit once before the underlying data or schema changes. An expired
review throws. Renaming a select label keeps its stored ID. Supply an
explicit mapping of old IDs to replacement IDs as the second argument to
`previewColumn` when removing a referenced option.

For a separate record grid derived from a worksheet, use
`previewImport(editor, { sheetId, firstRow, rows, idColumn, fields })`.
Map each field with `{ column, definition }` using zero-based coordinates
and a strict column definition. Use text IDs. Formula cells, errors,
numeric date serials and numeric cells mapped to text need explicit
resolution. Confirming creates a new grid and leaves the worksheet intact.

In **Strict**, inspect the stored values and try the invalid paste.
Change the final token to FALSE and undo the batch. Preview a label change,
then convert the text sample, resolve the invalid row, preview again and
undo the conversion. Choose the blank source column to see an import error.
Run the validation benchmark separately at both row counts.

## Sort from a column header

Activate a header with a click, Enter or Space. Successive activations sort
ascending, descending and then restore source order. Records with equal keys
keep their source order. Strict fields sort by their declared types. Flexible
fields compare strings. Editing a sort key can move the record immediately.

Both record editors accept `editor.dispatchCommand(RESET_SORT_COMMAND, undefined)`.
This restores the original ID order and retains the current values. View
changes leave data history intact. In **Strict**, choose 50,000 or 100,000
validation rows and **Run sorting** to time a complete cycle independently of
rendering. The benchmark checks every ID, key and tie after each operation.
