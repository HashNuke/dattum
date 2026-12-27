import {
  createWorkbook,
  createDataGrid,
  createAgentWriter,
  address,
  readStoredCell,
  type CorrectionResult,
  createSpreadsheet,
  createWorkbookPresenter,
  createAgentReader,
  type StoredCell,
} from "@dattum/core";
const fields = ["Region", "Product", "Units", "Price", "Amount"];
const data = [
  ["East", "Tea", 2, 4.5, 9],
  ["East", "Coffee", 1, 6, 6],
  ["West", "Tea", 3, 4.5, 13.5],
  ["West", "Coffee", 2, 6, 12],
];
function sales(rows: number) {
  function* cells(): Generator<StoredCell> {
    for (let row = 0; row <= rows; row++) {
      const line = row ? data[(row - 1) % 4] : fields;
      for (const [column, value] of line.entries())
        yield { row, column, value };
    }
  }
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "sales", name: "Sales", cells: cells() }]),
  });
  const table = {
    id: "orders",
    sheetId: "sales",
    row: 0,
    column: 0,
    fields,
    rows,
  };
  return { editor, table };
}
const group = {
  version: 1,
  groupBy: "Region",
  sum: "Amount",
  limit: 10,
} as const;

/** Presentation model for a trusted host inspecting the more limited agent view. */
export function salesTools() {
  const { editor, table } = sales(4),
    view = createWorkbookPresenter(editor);
  let restricted = false,
    version = 0,
    runId = 0,
    cursor: symbol | undefined;
  const policy = {
    actor: "analyst",
    version: () => version,
    field: (f: string) => f !== "Price",
    row: (row: number) => !restricted || row <= 2,
  };
  const reader = createAgentReader(editor, table, policy);
  let writable = true,
    serial = 0,
    outcome = "",
    review: string[] = [],
    acceptedRevision = -1;
  let active: { commit: () => string; cancel: () => void } | undefined;
  const stockGrid = createDataGrid({
    strict: true,
    columns: [{ field: "stock", title: "Stock", type: "number" }],
    rows: [{ id: "p1", stock: 10 }],
  });
  const stockTarget = { id: "p1", field: "stock" } as const;
  const writer = createAgentWriter(
    { editor, table },
    {
      ...policy,
      write: (row, field) =>
        writable && row === 1 && ["Units", "Amount"].includes(field),
    },
  );
  const strict = createAgentWriter(
    { grid: stockGrid },
    { ...policy, row: (id) => id === "p1", write: () => writable },
  );
  function clear() {
    active?.cancel();
    active = undefined;
    review = [];
  }
  function show<R extends string | number>(
    client: {
      commit: (token: symbol) => CorrectionResult<R>;
      cancel: (token: symbol) => void;
    },
    result: CorrectionResult<R>,
  ) {
    outcome = result.code;
    if (result.code === "review") {
      review = result.changes.map(
        (c) =>
          (typeof c.row === "string"
            ? c.row + " " + c.field
            : address({ row: c.row, column: fields.indexOf(c.field) })) +
          " · " +
          String(c.expected) +
          " → " +
          String(c.value),
      );
      active = {
        commit: () => {
          const before = editor.getChangeRevision();
          const receipt = client.commit(result.token);
          if (
            client === writer &&
            receipt.code === "accepted" &&
            receipt.revision > before
          )
            acceptedRevision = receipt.revision;
          return receipt.code;
        },
        cancel: () => client.cancel(result.token),
      };
    }
    refresh();
  }
  function current(column: number) {
    const value = readStoredCell(editor.getWorkbook().sheets[0], {
      row: 1,
      column,
    });
    if (typeof value === "object") return null;
    return value ?? null;
  }
  let westOnly = false;
  const listeners = new Set<() => void>();
  function snapshot(lines: string[] = []) {
    const description = reader.describe();
    return {
      lines,
      review,
      outcome,
      writable,
      stock: stockGrid.getField(stockTarget),
      canUndo:
        acceptedRevision === editor.getChangeRevision() && editor.canUndo(),
      more: !!cursor,
      restricted,
      revision: editor.getChangeRevision(),
      fields: description.ok ? description.fields.join(", ") : description.code,
    };
  }
  let state = snapshot();
  function refresh(lines?: string[]) {
    state = snapshot(lines);
    for (const notify of listeners) notify();
  }
  function invalidate() {
    runId++;
    refresh();
  }
  const stop = editor.subscribe(invalidate);
  return {
    editor,
    view,
    table,
    policy,
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    allow(enabled: boolean) {
      writable = enabled;
      version++;
      invalidate();
    },
    propose() {
      clear();
      show(
        writer,
        writer.preview({
          version: 1,
          transactionId: "sales-" + ++serial,
          baseRevision: editor.getChangeRevision(),
          operations: [
            { row: 1, field: "Units", expected: current(2), value: 4 },
            { row: 1, field: "Amount", expected: current(4), value: 18 },
          ],
        }),
      );
    },
    compete() {
      const amount = current(4);
      if (amount !== null && typeof amount !== "number") {
        outcome = "Amount must be numeric";
        refresh();
        return;
      }
      editor.apply(editor.getChangeRevision(), [
        {
          sheetId: "sales",
          row: 1,
          column: 4,
          value: typeof amount === "number" ? amount + 1 : 10,
        },
      ]);
    },
    stock(value: string | number) {
      clear();
      show(
        strict,
        strict.preview({
          version: 1,
          transactionId: "stock-" + ++serial,
          baseRevision: stockGrid.getState().revision,
          operations: [
            {
              row: "p1",
              field: "stock",
              expected: stockGrid.getField(stockTarget),
              value,
            },
          ],
        }),
      );
    },
    approve() {
      if (active) {
        outcome = active.commit();
        clear();
        refresh();
      }
    },
    reject() {
      clear();
      outcome = "Rejected";
      refresh();
    },
    undo() {
      if (state.canUndo) {
        editor.undo();
        outcome = "Undone";
        refresh();
      }
    },
    restrict(active: boolean) {
      restricted = active;
      version++;
      invalidate();
    },
    async run(action: "group" | "read" | "next" | "price" | "detail") {
      if (action !== "next") westOnly = action === "detail";
      const id = ++runId,
        revision = editor.getChangeRevision();
      const result =
        action === "group"
          ? await reader.query({ ...group, revision })
          : await reader.readRange({
              version: 1,
              revision,
              fields:
                action === "price"
                  ? ["Price"]
                  : ["Region", "Product", "Amount"],
              limit: 2,
              cursor: action === "next" ? cursor : undefined,
              where: westOnly ? { field: "Region", equals: "West" } : undefined,
            });
      if (id !== runId) return;
      cursor = result.ok ? result.cursor : undefined;
      if (result.ok && !result.rows.length)
        return refresh(["No matching rows"]);
      refresh(
        result.ok
          ? result.rows.map((row) =>
              "key" in row
                ? String(row.key) + " · " + row.total.toFixed(2)
                : "Row " + (row.row + 1) + " · " + row.values.join(" · "),
            )
          : [result.code],
      );
    },
    dispose() {
      clear();
      runId++;
      stop();
      view.dispose();
      listeners.clear();
    },
  };
}
/** Compare direct scans of a fixed Sales distribution. Fixture construction is outside the timings. */
export async function queryWorkload(
  rows: 200 | 50000 | 100000,
  signal: AbortSignal,
) {
  if (signal.aborted) throw Error("cancelled");
  const { editor, table } = sales(rows);
  let scanned = 0;
  const reader = createAgentReader(editor, table, {
    actor: "benchmark",
    version: () => 0,
    field: () => true,
    row: () => {
      scanned++;
      return true;
    },
  });
  async function measure(phase: string, revision: number) {
    scanned = 0;
    const start = performance.now();
    const result = await reader.query({ ...group, revision }, signal);
    const elapsedMs = performance.now() - start;
    if (!result.ok) throw Error(result.code);
    const east = result.rows.find((r) => r.key === "East")?.total,
      west = result.rows.find((r) => r.key === "West")?.total;
    if (
      scanned !== rows ||
      east !== (rows / 4) * 15 + revision * 9 ||
      west !== (rows / 4) * 25.5 ||
      result.truncated ||
      result.rows.length !== 2
    )
      throw Error("Unexpected aggregate");
    return {
      phase,
      elapsedMs,
      scanned,
      output: result.rows.length,
      revision: result.revision,
      east,
      west,
      truncated: result.truncated,
    };
  }
  const runs = [await measure("first", 0), await measure("repeat", 0)];
  editor.apply(0, [{ sheetId: "sales", row: 1, column: 4, value: 18 }]);
  runs.push(await measure("edited", 1));
  return { scenario: "query.group", rows, runs };
}
