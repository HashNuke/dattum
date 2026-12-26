import {
  createWorkbook,
  readStoredCell,
  createSpreadsheet,
  createTableSource,
  formatNumber,
} from "@dattam/core";
const name = "SalesData",
  sheetId = "sales";
const records = [
  ["East", "Tea", 2, 4.5],
  ["East", "Coffee", 1, 6],
  ["West", "Tea", 3, 4.5],
  ["West", "Coffee", 2, 6],
];
export function salesTable(duplicate = false) {
  const headers = [
    "Region",
    duplicate ? "Region" : "Product",
    "Units",
    "Unit price",
    "Amount",
  ];
  const cells = [headers, ...records].flatMap((values, row) =>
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
          rows: 4,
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
    rows: 5,
    product: { field: "Amount", left: "Units", right: "Unit price" },
  });
  const editor = createSpreadsheet({ workbook: draft.getWorkbook() }),
    source = createTableSource(editor, name);
  let filter = "",
    descending: boolean | undefined;
  const listeners = new Set<() => void>();
  function snapshot() {
    const {
      records: rows,
      revision,
      table,
    } = source.read({
      filter: filter ? { field: "Product", equals: filter } : undefined,
      sort:
        descending === undefined ? undefined : { field: "Units", descending },
    });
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
      filter,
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
    filter(product: string) {
      filter = product;
      refresh();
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
