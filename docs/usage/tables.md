# Named worksheet sources

## Create a table on your worksheet

1. Open **Spreadsheet → Sales**. Click C2, choose **Data → Create table** and leave the suggested A1:E9 range. Check that **Amount** is **Units × Unit price**.
2. Choose **Review table**. Check the source sheet, range, inferred field types and number of new formulas. The sample already contains the eight formulas. Choose **Create table** to bind the data in a single undo step.
3. Choose **Select table** to highlight the range. A10 contains the totals label, so this table has no room to grow. The message names the occupied cell. Undo removes the definition and leaves the original formulas.
4. Switch to **Inventory**, click A1 and choose **Data → Create table**. Review A1:C5 and create the table. Enter Jam, 12 and 2, then choose **Append record**. A6:C6 now holds the new row. D6 and E6 stay blank. Use Undo and Redo to remove and restore the row.

**Data → Tables** reopens the manager for the active sheet. Choose a table by name. If a required input is missing, **Select table** can still locate the data. Repair the indicated cell on the sheet before appending. An edit or selection change on the same sheet requires you to check the destination. Switching sheets discards an unfinished record. If a field type changes, discard the old input and reenter the values.

### Try a calculated column

In a new blank workbook type the following data starting at B13. Leave E14 and E15 empty.

| Product | Units | Price | Amount |
| ------- | ----: | ----: | -----: |
| Tea     |     2 |   4.5 |        |
| Coffee  |     1 |     6 |        |

Select B13:E15 and choose **Data → Create table**. Name the table Products. Enable **Calculate last column**, select Units and Price and review the two proposed formulas. Create the table. E14 and E15 show 9 and 6. Append Cocoa, 4 and 3.5. E16 shows 14. Change C16 to 5 to see 17.5. The generated source is `=C16*D16`.

Use one type per input field and supply a value in each row. The calculated field must be the last one. Its cells must be empty or contain the exact same-row A1 product, without a cache, spaces or dollar anchors. Dattum rejects a different formula before changing anything. An append uses existing formatting at the destination, including column defaults. It leaves formulas and styles in neighboring columns alone.

### Embed the controller

```ts
import { createWorksheetTables } from "@dattum/core";

// Use a presenter for a trusted, newly authored workbook with formula entry.
const tables = createWorksheetTables(presenter);
try {
  const plan = tables.review({
    name: "Products",
    range: "B13:E15",
    product: { left: "Units", right: "Price" },
  });
  // In a UI, display plan.fields and plan.fill before confirming.
  plan.create();
  const current = tables.inspect("Products");
  if (!current.blocked) current.append(["Cocoa", "4", "3.5"]);
  tables.inspect("Products").select();
} finally {
  tables.dispose();
}
```

Call `tables.headers(range)` to populate factor choices. Use the exact returned labels as option values. In HTML, set the value explicitly to preserve repeated spaces. `tables.names()` lists the active sheet's tables. Inspect again after each edit, selection or sheet change. A review or inspection belongs to one exact presenter snapshot. Dispose the controller when closing the tool.

Supply literal text and raw decimals in source field order. The decimal parser accepts up to 15 significant digits. Boolean fields accept true and false, ignoring case. Omit the product from append input. Headers must be distinct ignoring case and use plain text without surrounding whitespace or structured-reference delimiters. Use up to 63 ASCII letters, digits and underscores for a table name. Start with a letter or underscore and avoid cell references and XML escape sequences. This is a limited naming and calculation subset.

For the generated Products workbook, LibreOffice Calc 26.2.7.3 recognized B13:E16, recalculated 9, 6 and 17.5, and changed E16 to 35 after C16 became 10. openpyxl 3.1.5 confirmed the four labels, table and auto-filter ranges, calculated-column expression and A1 source. All eight package parts passed the corresponding OPC or Transitional XML schema checks. Dattum reopened the binding and warned that preserving imported tables requires retaining the original package. This example has no desktop Excel result.

## Summarize a range or table

1. Open **Spreadsheet → Sales**. Click C2, then **Data → Pivot table**. Keep A1:G9 and choose **Create pivot table**. The report shows a **$90.00** total for eight sales, grouped by Region and Product.
2. Select **$9.00** at East and Tea. Choose row **2** to highlight the contributing cells on Sales. Change C2 to 4. The sheet recalculates and the report marks its previous results as stale. Choose **Refresh** to see **$99.00**.
3. Choose **Fields**. Set **Filter field** to Product, **Filter value** to Tea and choose **Apply fields**. The total is now **$49.50**. Set **Summarize by** to Count for three orders. Use **All rows** to remove the filter.
4. Choose **Change source** to select another range or a table on this sheet. Close the pane with Escape. Opening another tool or switching worksheets closes the current report.

For your own data, select a rectangle with at least three columns and a row of unique text headers. Leave summary rows outside the selection. You can also enter the address or choose a named table under **Pivot source**. Every source record participates, regardless of earlier list sorting and filtering. Use the report's filter for an exact match on one populated field. You can page through long lists of choices.

Use three different fields for rows, columns and values. Keep one data type per field. Sum requires numbers and Count includes any populated measure. Both ignore missing and empty measures. Empty text and absent cells form different groups on the axes. Grouping and filtering use original values and case-sensitive text. A group with no contributing records has a zero result.

The report adds values in worksheet order before formatting. A single shared number, currency or percentage format carries through to sums. Mixed formats, dates and times use General for totals. Numeric group labels retain a shared date or time format. Counts are plain integers.

### Use the worksheet controller

```ts
import { createWorksheetPivot } from "@dattum/core";

// Use a presenter with formula entry enabled on a trusted, authored workbook.
// To bind a named source instead, pass { table: "Orders" }.
const pivot = createWorksheetPivot(presenter, { range: "A1:G9" });
try {
  const report = pivot.refresh({
    row: "Region",
    column: "Product",
    value: "Amount",
    aggregate: "sum",
  });
  const total = report.display(report.total);
  if (!pivot.stale(report)) {
    const page = pivot.details(report, report.total);
    if (page.records.length) page.jump(page.records[0]);
  }
} finally {
  pivot.dispose();
}
```

A report belongs to one source, presenter and revision. Refresh after any workbook edit, undo, redo or locale change. Only the latest report can open records. Select an actual member of the returned page to jump. Rebind after switching sheets, changing field names or types, adding a table record or changing the workbook structure. Finish pending edits and paste reviews first.

The source limit is 100,000 data rows, 256 columns and one million cells including headers. Avoid merged cells, formula errors and imported caches. The report allows 4,096 row groups, 256 column groups and 65,536 intersections. The pane shows up to ten rows and six columns per page, with totals over the entire filtered source. Contributor pages hold up to twenty records and filter pages hold up to one hundred choices. Source rows are identified by their worksheet row number or by their named table record ID.

Both **File → Download XLSX** and **File → Download Strict XLSX** save the supported worksheet data and named tables. The local report lasts only while it is open. For a file that contains a PivotTable, see the [separate export example](#export-an-editable-pivottable).

## Use a table as a data source

Open **Summarize sales with a pivot table** in the playground. Sort by units and filter to Tea.
Change C2 to 4, save, then append West Tea. The table total goes from
40.50 to 49.50 to 54.00. The original E2:E5 total stays at 49.50 after append.
Undo removes the entire new row including its calculated amount. Under **Developer details**, choose **Try duplicate headers** to see a rejected definition.

```ts
import { createTableSource } from "@dattum/core";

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

### Read a table once without an editor

Use a checkout build or a release containing the three snapshot helpers below. They are unavailable in 0.0.1. In the **Summarize sales with a pivot table** demo, choose **Download Sales table**. The download checks every record against the source in worksheet order. Filtering to Tea still leaves four sales in the initial workbook.

Use `readTableSnapshot` only when authorized to calculate the entire workbook. Formulas can read hidden sheets and other cells outside the table. The following example creates its own trusted input. An application receiving a workbook from a worker can apply the same restoration step to its structured clone.

```js
import {
  createWorkbook,
  restoreWorkbook,
  withImportedTable,
  readTableSnapshot,
} from "@dattum/core";

const original = createWorkbook([
  {
    id: "s",
    name: "Sales",
    cells: [
      { row: 0, column: 0, value: "Units" },
      { row: 0, column: 1, value: "Double" },
      { row: 1, column: 0, value: 3 },
      { row: 1, column: 1, value: { formula: "A2*2", cached: 42 } },
    ],
  },
]);
const copy = restoreWorkbook(structuredClone(original));
const bound = withImportedTable(copy, {
  name: "SalesData",
  sheetId: "s",
  row: 0,
  column: 0,
  rows: 2,
  columns: 2,
});
const sales = readTableSnapshot(bound, "SalesData");
console.log(sales.records[0].values); // [3, 6]
```

- `restoreWorkbook` validates the snapshot under the editor's restoration rules. It keeps both revisions and reconstructs dimensions from stored cells. It does not evaluate formulas or grant file permissions.
- Use `withImportedTable` while importing a revision-zero document that lacks this binding. It validates existing cells, including any declared product formulas. If one definition fails, keep the previous snapshot. For a table already bound by `importXlsx`, skip this step. For a live edit use `editor.defineTable`.
- `readTableSnapshot` returns the document revision, table and immutable records. It calculates from stored inputs, even when a formula has a different saved result. Unknown tables and errored cells throw. For repeated reads and edits use `createTableSource` and dispose it when finished.

## Workbook download

Choose **Download Sales table** after the append. The playground writes
and reopens a fresh XLSX locally. The worksheet contains A1 formulas such
as `C6*D6`. The table definition additionally describes the calculated
column using qualified current-row references.

Use `exportXlsx(book, { mode: "formatted", source: "new", blocked: [] })`
for a newly authored table. Add `dialect: "strict"` to these options to
write a Strict workbook. Try this on **Sales** in the main spreadsheet.

1. Click C2, choose **Data → Create table** and check the range A1:E9.
2. Enter **Orders** as the table name. Keep **Calculate last column** selected.
3. Choose **Review table**, then **Create table**. The total in E10 sits outside the table.
4. Choose **File → Download Strict XLSX**. Reopen the result and expand the table count in **Review import**. Check the name Orders, the sheet, the range and the calculated column.

In either dialect the reader can bind simple worksheet tables
with matching literal headers and this exact product form. Unsupported
definitions can leave just the worksheet cells and a diagnostic. Check
`blocked` before offering any save. Retain the original bytes for imported
tables. A consumer can keep the A1 formulas and omit the table's column
rule on save. Dattum then opens that column as an ordinary field. An
auto-filter with an unknown or mismatched range prevents binding the
affected table. Table styles, filter criteria, totals rows and general structured expressions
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
import { buildPivot, filterRecords, createTableSource } from "@dattum/core";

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

1. Open **Summarize sales with a pivot table**. The four initial orders total $40.50.
2. Choose **Strict** or **Transitional** under **Download format**. The choice applies to both downloads. **Download Sales table** writes the source table. **Download PivotTable** also includes a native report, its cached source records and a separate Summary sheet.
3. Choose **Download PivotTable**. The demo reopens the file locally and compares every sales row with the original, including sales hidden by view filters. Check for **Checked all 4 sales in worksheet order** and a total of **$40.50**. The report download also checks the grouping and total. During the check the same button cancels the download.
4. Open the download in the main spreadsheet. In **Review import**, expand **1 PivotTable**. The original range is Sales!A1:E5. The report sums Amount by Region and Product. Expand the source parts to see both references to the same cache.
5. To try the Calc input, return to the sales demo and choose **Open Calc example**. This replaces the sample with an editable copy of four sales. The demo turns the literal Amount values into calculated products. Change Units, refresh the report and swap Region and Product before downloading a new file.

To generate a Strict file from an authored book, supply a current revision and an empty destination worksheet. Omit `dialect` for Transitional output.

```ts
const book = editor.getWorkbook();
const bytes = await exportXlsx(book, {
  mode: "formatted",
  source: "new",
  blocked: [],
  dialect: "strict",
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

The worker recalculates one unfiltered sum using two text dimensions, a numeric measure and homogeneous, populated source columns. The exported constant `pivotSourceCellLimit` is 50,000 source cells excluding headers. For five fields, that allows 10,000 data rows. Larger requests fail with `XlsxError` code `limit` before the worker receives the workbook. Filters and other aggregates fail with `unsupported`. In-memory pivot analysis has separate limits. The demo limits downloads to Region and Product with Sum of Amount.

On import, inspect `result.pivot` for the source and destination IDs, source rectangle and grouping definition. Recognition requires a matching local report, worksheet output, relationships and indexed cache in the supported layout. Unsupported layouts such as shared caches remain unbound. Retain the original bytes and honor `result.blocked` even for recognized reports.

LibreOffice Calc 26.2.7.3 produced the Transitional test input. It also opened the four-order Dattum outputs in both dialects and refreshed $40.50 to $58.50 after C2 changed from 2 to 6. In a separate five-order test Calc refreshed the generated report from 54 to 63 after editing Sales C2 from 4 to 6. Swapping the two dimensions retained 63. Desktop Excel interoperability remains unverified.
