import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createFormulaTrace,
  type StoredCell,
} from "@dattam/core";

/** Time a checked trace and replacement on an isolated authored workbook.
 * Keep formula count constant between the representative and stress sizes
 * so the extra independent scalar rows are the only workload change. */
export function traceWorkload(rows: 200 | 50000 | 100000) {
  const formulas = Math.min(rows, 10000);
  function* cells(): Generator<StoredCell> {
    for (let row = 0; row < rows; row++) {
      yield { row, column: 0, value: row + 1 };
      if (row < formulas)
        yield { row, column: 1, value: { formula: "A" + (row + 1) + "*2" } };
    }
  }
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([{ id: "s", name: "Sales", cells: cells() }]),
  });
  const pageSize = 25;
  const p = createWorkbookPresenter(editor, { entry });
  const trace = createFormulaTrace(p, { limit: pageSize });
  const resultCell = { sheetId: "s", row: 0, column: 1 };
  function read() {
    return p.getSnapshot().calculated!(resultCell);
  }
  try {
    const start = performance.now();
    const first = trace.read("dependents");
    const indexMs = performance.now() - start;
    if (first.matches.length !== 1 || read() !== 2)
      throw Error("Initial graph mismatch");
    const samples = [];
    for (let i = 0; i < 100; i++) {
      const row = (i * 17) % formulas;
      p.select({ row, column: 0 });
      const t = performance.now();
      const page = trace.read("dependents");
      samples.push(performance.now() - t);
      if (
        page.matches.length !== 1 ||
        page.matches[0].owner.row !== row ||
        !page.matches[0].editable
      )
        throw Error("Point lookup mismatch");
    }
    p.selectColumn(0);
    const begin = performance.now();
    const column = trace.read("dependents");
    const columnMs = performance.now() - begin;
    if (column.matches.length !== pageSize || !column.more)
      throw Error("Unbounded column lookup");
    p.select({ row: 0, column: 0 });
    const page = trace.read("dependents");
    const requested = performance.now();
    const review = trace.preview!(page, page.matches, "A2");
    const reviewMs = performance.now() - requested;
    if (
      review.formulas.length !== 1 ||
      review.formulas[0].after !== "A2*2" ||
      editor.getChangeRevision() !== 0
    )
      throw Error("Incorrect replacement preview");
    const ready = performance.now();
    review.apply();
    const applied = performance.now();
    const after = trace.read("dependents");
    const refreshMs = performance.now() - applied;
    const result = read();
    if (after.matches.length || result !== 4)
      throw Error("Graph failed to refresh");
    const beforeUndo = performance.now();
    p.undo();
    const undoMs = performance.now() - beforeUndo;
    const restored = read();
    if (restored !== 2 || trace.read("dependents").matches.length !== 1)
      throw Error("Undo failed");
    return {
      scenario: "formula.trace",
      rows,
      formulas,
      pageSize,
      pointSamples: samples.length,
      pointP95Ms: samples.sort((a, b) => a - b)[94],
      indexMs,
      columnMs,
      reviewMs,
      applyMs: applied - ready,
      refreshMs,
      undoMs,
      result,
      restored,
    };
  } finally {
    trace.dispose();
    p.dispose();
  }
}
