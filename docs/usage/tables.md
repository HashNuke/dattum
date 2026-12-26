# Named worksheet sources

Open **Summarize sales with a pivot table** in the playground. Sort by units and filter to Tea.
Change C2 to 4, save, then append West Tea. The table total goes from
40.50 to 49.50 to 54.00. The original E2:E5 total stays at 49.50 after append.
Undo removes the entire new row including its calculated amount. Under **Developer details**, choose **Try duplicate headers** to see a rejected definition.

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

## Workbook download

Choose **Download Sales table** after the append. The playground writes
and reopens a fresh XLSX locally. The worksheet contains A1 formulas such
as `C6*D6`. The table definition additionally describes the calculated
column using qualified current-row references.

Use `exportXlsx(book, { mode: "formatted", source: "new", blocked: [] })`
for a newly authored table. The reader can bind simple worksheet tables
with matching literal headers and this exact product form. Unsupported
definitions can leave just the worksheet cells and a diagnostic. Check
`blocked` before offering any save. Retain the original bytes for imported
tables. Styles, filters, totals rows and general structured expressions
are outside this round-trip check.

For `packages/xlsx/fixtures/sales-table.xlsx`, LibreOffice Calc 26.2.7.3
recognized SalesData at A1:E6 without prompting. Recalculation yielded
18, 6, 13.50, 12 and 4.50. openpyxl 3.1.5 verified the table range,
calculated column definition and currency formats in D6 and E6. All nine
package parts passed the corresponding OPC or Transitional XML schema.
Desktop Excel behavior remains unverified.

## Filter a sales list and refresh a summary

1. Open **Summarize sales with a pivot table**. Choose the filter button beside Product. Set **Equals**
   to Tea and apply. The sidebar can combine conditions across fields.
   Two of four rows remain visible. Clear filters to restore all four.
2. Change C2 to 4. The summary keeps its previous result until you choose
   **Refresh pivot**. The grand total then becomes $49.50.
3. Choose Tea in **Report filter**. Click the $31.50 total to find rows 2
   and 4. This filter affects the report independently of the visible list.
4. Drag Product to Rows or change the Rows dropdown to swap axes. Select
   Count to count nonempty values. Sum requires a numeric measure.

```ts
import { buildPivot, filterRecords, createTableSource } from "@dattam/core";

const sales = createTableSource(editor, "SalesData");
const input = sales.read();
sales.dispose();
const visible = filterRecords(input.records, input.table.fields, [
  { field: "Units", op: "gt", value: 1 },
]);
const summary = buildPivot(input, {
  row: "Region",
  column: "Product",
  value: "Amount",
  aggregate: "sum",
});
```

Filter before sorting or windowing. Visibility does not authorize access.
The pivot requires a complete trusted snapshot. Refresh after source edits
before using contributor IDs. Grouping uses typed keys and physical source
order. Limits are 4,096 row keys, 256 column keys and 65,536 intersections.
The table export omits the local summary.

Under **Developer details → Measure pivot refresh**, run 50,000 or 100,000 rows. The initial
read and aggregation use both products. Timed refresh reads the edited source
and groups only Tea. The worker independently verifies the grand totals and refreshed Tea groups. The figures
are single runs, excluding setup, rendering and verification.

## Export an editable PivotTable

In **Summarize sales with a pivot table**, open the Calc example to replace the current sample. The demo reads the bundled workbook locally, copies four Sales rows into a new table and turns the literal Amount values into calculated products. Change Units, refresh the report and swap Region and Product. Download PivotTable creates a new file with the source, report cells, report definition and cache.

```ts
const book = editor.getWorkbook();
const bytes = await exportXlsx(book, {
  mode: "formatted",
  source: "new",
  blocked: [],
  pivot: {
    source: "SalesData",
    sheetId: "summary",
    revision: book.revision,
    definition: {
      row: "Region",
      column: "Product",
      value: "Amount",
      aggregate: "sum",
    },
  },
});
```

Pass a newly authored workbook with an empty destination sheet and a current report revision. The worker recalculates one unfiltered sum using two text dimensions, a numeric measure and homogeneous, populated source columns. The limit is 50,000 source cells excluding headers. In-memory pivot analysis has separate limits. The demo limits downloads to Region and Product with Sum of Amount.

On import, inspect `result.pivot` for the source and destination IDs, source rectangle and grouping definition. Recognition requires a matching local report, worksheet output, relationships and indexed cache in the supported layout. Unsupported layouts such as shared caches remain unbound. Retain the original bytes and honor `result.blocked` even for recognized reports.

LibreOffice Calc 26.2.7.3 produced the test input. In the reverse direction Calc refreshed the generated report from 54 to 63 after editing Sales C2 from 4 to 6. Swapping the two dimensions retained 63. Desktop Excel interoperability remains unverified.
