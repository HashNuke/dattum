import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createAgentReader,
  type StoredCell,
} from "@dattam/core";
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
  let westOnly = false;
  const listeners = new Set<() => void>();
  function snapshot(lines: string[] = []) {
    const description = reader.describe();
    return {
      lines,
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
