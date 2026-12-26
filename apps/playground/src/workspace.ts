import {
  createCalculation,
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  registerCopyPolicy,
  type StoredValue,
  type Workbook,
  type WorkbookPresenter,
} from "@dattam/core";

function cells(rows: (StoredValue | undefined)[][]) {
  return rows.flatMap((values, row) =>
    values.flatMap((value, column) =>
      value === undefined ? [] : [{ row, column, value }],
    ),
  );
}

/** Seed the data and styles in revision zero. Loading a sample is never an undo step. */
function starter() {
  const orders = [
    ["East", "Tea", 2, 4.5],
    ["East", "Coffee", 1, 6],
    ["West", "Tea", 3, 4.5],
    ["West", "Coffee", 2, 6],
    ["North", "Tea", 4, 4.5],
    ["North", "Coffee", 2, 6],
    ["East", "Cocoa", 3, 3],
    ["West", "Juice", 3, 3.5],
  ];
  const headings = { bold: true, color: "#FFFFFF", fill: "#25549F" };
  return createWorkbook(
    [
      {
        id: "sales",
        name: "Sales",
        cells: cells([
          [
            "Region",
            "Product",
            "Units",
            "Unit price",
            "Amount",
            "Tax rate",
            "With tax",
          ],
          ...orders.map((order, i) => [
            ...order,
            { formula: "C" + (i + 2) + "*D" + (i + 2) },
            [0.125, 0.1, 0.075, 0.05][i % 4],
            { formula: "E" + (i + 2) + "+E" + (i + 2) + "*F" + (i + 2) },
          ]),
          [
            "Total",
            undefined,
            undefined,
            undefined,
            { formula: orders.map((_, i) => "E" + (i + 2)).join("+") },
            undefined,
            { formula: orders.map((_, i) => "G" + (i + 2)).join("+") },
          ],
        ]),
      },
      {
        id: "inventory",
        name: "Inventory",
        cells: cells([
          ["Product", "Stock", "Reserved", "Available", "Reorder at"],
          ...[
            ["Tea", 24, 4, 10],
            ["Coffee", 16, 1, 8],
            ["Cocoa", 8, 5, 5],
            ["Juice", 32, 7, 10],
          ].map(([product, stock, reserved, reorder], i) => [
            product,
            stock,
            reserved,
            { formula: "B" + (i + 2) + "-C" + (i + 2) },
            reorder,
          ]),
        ]),
      },
    ],
    1900,
    [
      ...["sales", "inventory"].map((sheetId) => ({
        sheetId,
        row: 0,
        column: 0,
        rows: 1,
        columns: sheetId === "sales" ? 7 : 5,
        appearance: headings,
      })),
      {
        sheetId: "sales",
        row: 1,
        column: 3,
        rows: 9,
        columns: 2,
        code: '"$"#,##0.00',
      },
      {
        sheetId: "sales",
        row: 0,
        column: 5,
        rows: 1048576,
        columns: 1,
        code: "0.0%",
      },
      {
        sheetId: "sales",
        row: 1,
        column: 6,
        rows: 9,
        columns: 1,
        code: '"$"#,##0.00',
      },
      {
        sheetId: "sales",
        row: 9,
        column: 0,
        rows: 1,
        columns: 4,
        appearance: { bold: true, fill: "#E4EEFF", color: "#143975" },
      },
      {
        sheetId: "sales",
        row: 9,
        column: 4,
        rows: 1,
        columns: 3,
        appearance: {
          bold: true,
          fill: "#E4EEFF",
          color: "#143975",
          align: "right",
        },
      },
      {
        sheetId: "sales",
        row: 1,
        column: 2,
        rows: 8,
        columns: 5,
        appearance: { align: "right" },
      },
      {
        sheetId: "inventory",
        row: 1,
        column: 1,
        rows: 4,
        columns: 4,
        appearance: { align: "right" },
      },
    ],
  );
}

function authored(id: number, name: string, book: Workbook) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: book,
  });
  const presenter = createWorkbookPresenter(editor, {
    calculate: createCalculation,
    entry,
  });
  const release = registerCopyPolicy(presenter, () => true);
  return {
    id,
    name,
    origin: "authored" as const,
    editor,
    presenter,
    dispose() {
      release();
      presenter.dispose();
    },
  };
}
export type WorkspaceDocument = ReturnType<typeof authored>;
type Selection = ReturnType<WorkbookPresenter["getSnapshot"]>;

/** Keep active views alive while the SPA visits a guide. Only close or final teardown disposes them. */
export function createWorkspace() {
  const sample = authored(0, "Sales workbook", starter());
  sample.presenter.select({ row: 1, column: 2 });
  const documents = new Map([[sample.id, sample]]);
  const listeners = new Set<() => void>();
  let next = 1,
    closed = false;
  function snapshot(active: WorkspaceDocument) {
    return Object.freeze({
      active,
      documents: Object.freeze([...documents.values()]),
    });
  }
  let state = snapshot(sample);
  function publish(active: WorkspaceDocument) {
    state = snapshot(active);
    for (const fn of listeners) fn();
  }
  function check() {
    if (closed) throw Error("Workspace closed");
  }
  return {
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      check();
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    newBlank() {
      check();
      const id = next++;
      const doc = authored(
        id,
        "Book " + id,
        createWorkbook([{ id: "first", name: "Sheet 1" }]),
      );
      documents.set(id, doc);
      publish(doc);
    },
    switchTo(id: number) {
      check();
      const doc = documents.get(id);
      if (!doc) throw Error("Unknown workbook");
      if (state.active !== doc) publish(doc);
    },
    close(id: number, expected: Selection) {
      check();
      const current = state.active;
      if (id !== current.id || current.presenter.getSnapshot() !== expected)
        throw Error("Workbook changed");
      if (current === sample) throw Error("Keep the starter workbook open");
      documents.delete(id);
      try {
        publish(sample);
      } finally {
        current.dispose();
      }
    },
    dispose() {
      closed = true;
      listeners.clear();
      for (const doc of documents.values()) doc.dispose();
      documents.clear();
    },
  };
}
export type Workspace = ReturnType<typeof createWorkspace>;
