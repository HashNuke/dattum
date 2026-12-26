# Named worksheet sources

Open **Pivots** in the playground. Sort by units and filter to Tea.
Change C2 to 4, save, then append West Tea. The table total goes from
40.50 to 49.50 to 54.00. The original E2:E5 total stays at 49.50 after append.
Undo removes the entire new row including its calculated amount. Try duplicate
headers to see a rejected definition.

```ts
import { createTableSource } from "@dattam/core";

// The Sales worksheet has headers in A1:E1 and four input records.
editor.defineTable(editor.getChangeRevision(), {
  name: "SalesData",
  sheetId: "sales",
  row: 0,
  column: 0,
  rows: 5,
  columns: 5,
  product: { field: "Amount", left: "Units", right: "Unit price" },
});
const source = createTableSource(editor, "SalesData");
const snapshot = source.read({ sort: { field: "Units", descending: true } });
source.edit(
  snapshot.revision,
  snapshot.records.find((r) => r.row === 1)!.id,
  "Units",
  4,
);
editor.appendTable(editor.getChangeRevision(), "SalesData", [
  "West",
  "Tea",
  1,
  4.5,
]);
console.log(source.sum("SalesData[Amount]"));
source.dispose();
```

Rows include the header in the definition. `source.binding()` returns the
literal agent mapping whose row count excludes the header. Rebind agent
tools after definition, append or history changes to table shape.
Access policies still apply. The local source is trusted and supplies
fresh calculation results. Agent access to derived cells remains restricted.

Source sorting and equality filters affect read order and visibility only.
Record IDs identify physical rows in the current document session, survive
undo and redo and must be rebound on file reopen. The sum helper accepts
a single named column. It is separate from the formula parser. The last
field can be a same-row multiplication of two numeric inputs, stored as
ordinary A1 formulas. No other structured formula syntax is implied.
Only unused cells can receive an append. Direct header edits, overwriting
calculated fields, merging across tables and inserting into a table sheet
are blocked. Up to 32 non-overlapping tables, 100,000 data rows, 256 columns
and one million cells per table are supported. Header names must be distinct
ignoring case and cannot contain structured-reference delimiters.
