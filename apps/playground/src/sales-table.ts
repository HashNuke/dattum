import {
  buildPivot,
  filterRecords,
  type ColumnFilter,
  type PivotCell,
  type PivotDefinition,
  createWorkbook,
  readStoredCell,
  createSpreadsheet,
  createTableSource,
  formatNumber,
} from "@dattum/core";
const name = "SalesData",
  sheetId = "sales";
const records = [
  ["East", "Tea", 2, 4.5],
  ["East", "Coffee", 1, 6],
  ["West", "Tea", 3, 4.5],
  ["West", "Coffee", 2, 6],
];
export function salesTable(duplicate = false, inputs = records) {
  const headers = [
    "Region",
    duplicate ? "Region" : "Product",
    "Units",
    "Unit price",
    "Amount",
  ];
  const cells = [headers, ...inputs].flatMap((values, row) =>
    values.map((value, column) => ({ row, column, value })),
  );
  const draft = createSpreadsheet({
    workbook: createWorkbook(
      [
        { id: sheetId, name: "Sales", cells },
        { id: "summary", name: "Summary" },
      ],
      1900,
      [
        {
          sheetId,
          row: 1,
          column: 3,
          rows: inputs.length,
          columns: 2,
          code: '"$"#,##0.00',
        },
      ],
    ),
  });
  draft.defineTable(0, {
    name,
    sheetId,
    row: 0,
    column: 0,
    columns: 5,
    rows: inputs.length + 1,
    product: { field: "Amount", left: "Units", right: "Unit price" },
  });
  const editor = createSpreadsheet({ workbook: draft.getWorkbook() }),
    source = createTableSource(editor, name);
  let filters: readonly ColumnFilter[] = [],
    descending: boolean | undefined;
  const listeners = new Set<() => void>();
  let pivot = buildPivot(source.read(), {
    row: "Region",
    column: "Product",
    value: "Amount",
    aggregate: "sum",
  });
  function snapshot() {
    const { records, revision, table } = source.read();
    const rows = [...filterRecords(records, table.fields, filters)];
    if (descending !== undefined)
      rows.sort(
        (a, b) =>
          (Number(a.values[2]) - Number(b.values[2])) * (descending ? -1 : 1),
      );
    const total = source.sum("SalesData[Amount]"),
      fixed = source.sum("SalesData[Amount]", 4);
    return {
      rows: rows.map((r) => {
        const cell = readStoredCell(editor.getWorkbook().sheets[0], {
          row: r.row,
          column: 4,
        });
        return {
          ...r,
          formula:
            typeof cell === "object" && "formula" in cell ? cell.formula : "",
        };
      }),
      table,
      revision,
      area: "A1:E" + table.rows,
      total,
      fixed,
      pivot,
      stale: revision !== pivot.revision,
      filters,
      descending,
      undo: editor.canUndo(),
      redo: editor.canRedo(),
    };
  }
  let state = snapshot();
  function refresh() {
    state = snapshot();
    for (const f of listeners) f();
  }
  const off = editor.subscribe(refresh);
  return {
    editor,
    source,
    getSnapshot: () => state,
    subscribe(f: () => void) {
      listeners.add(f);
      return () => {
        listeners.delete(f);
      };
    },
    edit(id: string, n: number) {
      if (!Number.isInteger(n) || n < 0 || n > 9999)
        throw Error("Enter whole units from 0 to 9999");
      source.edit(state.revision, id, "Units", n);
    },
    sort() {
      descending =
        descending === undefined ? true : descending ? false : undefined;
      refresh();
    },
    setFilters(next: readonly ColumnFilter[]) {
      const frozen = next.map((c) => Object.freeze({ ...c }));
      filterRecords([], state.table.fields, frozen);
      filters = Object.freeze(frozen);
      refresh();
    },
    refreshPivot(spec: PivotDefinition = pivot.definition) {
      const input = source.read(),
        report = buildPivot(input, spec);
      // Reconcile independently of grouping, presentation filters and view sort.
      const values = input.records.filter(
        (r) =>
          !spec.filter ||
          r.values[input.table.fields.indexOf(spec.filter.field)] ===
            spec.filter.equals,
      );
      const measure = input.table.fields.indexOf(spec.value);
      const total = values.reduce((sum, r) => {
        const value = r.values[measure];
        if (value === undefined || value === "") return sum;
        return sum + (spec.aggregate === "count" ? 1 : Number(value));
      }, 0);
      if (total !== report.total.value) throw Error("Check the source total");
      pivot = report;
      refresh();
    },
    drill(cell: PivotCell) {
      if (
        state.stale ||
        !(
          cell === pivot.total ||
          pivot.totals.includes(cell) ||
          pivot.rows.some((r) => r.total === cell || r.cells.includes(cell))
        )
      )
        throw Error("Refresh the report first");
      const wanted = new Set(cell.ids);
      return source.read().records.filter((r) => wanted.has(r.id));
    },
    append() {
      editor.appendTable(state.revision, name, ["West", "Tea", 1, 4.5]);
    },
    undo: editor.undo,
    redo: editor.redo,
    dispose() {
      off();
      source.dispose();
      listeners.clear();
    },
  };
}
export const money = (n: number) => formatNumber(n, '"$"#,##0.00');
export type SalesTable = ReturnType<typeof salesTable>;
