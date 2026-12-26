# Read a worksheet through a scoped client

Open **Agent tools** and choose **Group sales**. West totals 25.50 and
East totals 15.00. Edit E2 to 18 and repeat to see East at 24.00. The
Sales sample stores literal amounts. Changing Units alone leaves Amount
untouched. The host can see the full sheet. The analyst only sees authorized
query results. Try **Read Price** to see a denial and **Read rows** followed
by **Hide rows 4 and 5** to invalidate the next page.

```js
import { createAgentReader } from "@dattam/core";

const table = {
  id: "orders",
  sheetId: "sales",
  row: 0,
  column: 0,
  rows: 4,
  fields: ["Region", "Product", "Units", "Price", "Amount"],
};
const access = {
  actor: "analyst",
  version: () => 1,
  row: (row) => row <= 4,
  field: (name) => name !== "Price",
};
const client = createAgentReader(editor, table, access);
const info = client.describe();
if (info.ok) {
  const page = { version: 1, revision: info.revision, limit: 2 };
  const totals = await client.query({
    ...page,
    groupBy: "Region",
    sum: "Amount",
  });
  const detail = await client.readRange({
    ...page,
    fields: ["Product", "Amount"],
    where: { field: "Region", equals: "West" },
  });
}
```

Use a dedicated client for each authenticated principal. The host binds a
trusted sheet and exact header names, supplies synchronous policies and
increments their version whenever access changes. Coordinates are zero-based.
The header sits at the binding origin. The row count excludes it. Never pass
an editor or a callback supplied by a model through this boundary.

Results carry an exact committed revision. Pass the original request with
the returned cursor for the next page. Cursor symbols are local to the
client. They expire after 60 seconds or 32 newer cursors. Repeat a stale
query from the start. Raw values use null for blank. Grouping distinguishes
types and skips nonnumeric measures. Totals use JavaScript number arithmetic
and sort descending with first occurrence breaking ties. Errors and formulas
in requested values block the read. No cached totals are assumed current.

The default scan limits are 500,000 cell visits, 10,000 groups, 100 rows per
page, 65,536 bytes of serialized output and five seconds. The scanner yields
every 4,096 rows. Pass an AbortSignal as the second query argument. Each
page scans from the start. **Run scans** measures the first, repeated and
post-edit queries on a separate fixture. Download the report for the
runtime and viewport. Timings exclude workbook construction.
