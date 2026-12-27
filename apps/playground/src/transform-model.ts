import {
  createCalculation,
  createWorkbook,
  createSpreadsheet,
  readStoredCell,
  storedCells,
  address,
  parseAddress,
  type FormulaCell,
  type ReferencePreview,
} from "@dattum/core";
const at = (s: string) => ({ ...parseAddress(s), sheetId: "Sales" });
const f = (s: string, formula: string) => ({
  ...parseAddress(s),
  value: { formula },
});
const location = (p: FormulaCell) => p.sheetId + "!" + address(p);
/** Rehearse insertions and reviewed occurrence changes on separate, resettable data. */
export function transformModel() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "Sales",
        name: "Sales",
        cells: [
          { ...at("B5"), value: 3 },
          { ...at("C5"), value: 8 },
          f("D2", "$B$5+B5"),
          f("D3", "SUM(B2:B10)"),
          f("D4", "SUM(B:B)"),
          f("D8", "B2"),
          f("E1", "D2+1"),
          f("A2", 'INDIRECT("B5")'),
          f("A3", '"B5"'),
        ],
      },
      {
        id: "Summary",
        name: "Summary",
        cells: [f("A1", "SUM(Sales!B2:B10)"), f("A2", "Sales!$B5")],
      },
    ]),
  });
  const calc = createCalculation(editor),
    inspector = calc.dependencies();
  const listeners = new Set<() => void>();
  let locked = false,
    version = 0,
    review: ReferencePreview | undefined;
  function snapshot(message = "") {
    const book = editor.getWorkbook();
    const rows = book.sheets.flatMap((sheet) =>
      Array.from(storedCells(sheet), (c) => {
        const pos = { sheetId: sheet.id, row: c.row, column: c.column };
        const result = calc.read(pos),
          value = c.value;
        return {
          address: location(pos),
          formula:
            typeof value === "object" && "formula" in value
              ? "=" + value.formula
              : "",
          result:
            typeof result === "object" ? result.error : String(result ?? ""),
        };
      }),
    );
    return {
      revision: book.revision,
      rows,
      message,
      locked,
      pending: !!review,
      canUndo: editor.canUndo(),
      canRedo: editor.canRedo(),
      formula: rows.find((r) => r.address === "Sales!D2")?.formula,
      lines:
        review?.formulas.map(
          (d) =>
            location(d.from) +
            " =" +
            d.before +
            " → " +
            location(d.to) +
            " =" +
            d.after,
        ) ?? [],
    };
  }
  let state = snapshot();
  function refresh(message: string) {
    state = snapshot(message);
    for (const fn of listeners) fn();
  }
  function cancel() {
    if (review) editor.cancelReferences(review.token);
    review = undefined;
  }
  function attempt(fn: () => string) {
    try {
      refresh(fn());
    } catch (e) {
      cancel();
      refresh(e instanceof Error ? e.message : "Blocked");
    }
  }
  const policy = {
    version: () => version,
    allow: (c: FormulaCell) => !locked || location(c) !== "Sales!D2",
  };
  return {
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    protect(next: boolean) {
      locked = next;
      version++;
      refresh(next ? "D2 protected" : "D2 unlocked");
    },
    preview(operation: "row" | "column" | "retarget") {
      cancel();
      attempt(() => {
        const revision = state.revision;
        if (operation === "retarget") {
          const page = inspector.dependents({
            sheetId: "Sales",
            area: "B5",
            revision,
            limit: 100,
          });
          const ids = page.matches
            .filter(
              (m) =>
                m.kind === "static" &&
                location(m.owner) === "Sales!D2" &&
                m.area.top === m.area.bottom &&
                m.area.left === m.area.right,
            )
            .map((m) => m.id);
          if (!ids.length) throw Error("Reset to restore D2 references");
          review = editor.previewReferences(
            { kind: "retarget", revision, from: at("B5"), to: at("C5"), ids },
            policy,
          );
          const skipped = page.matches
            .filter((m) => !ids.includes(m.id))
            .map((m) => location(m.owner));
          return (
            "Skipped other overlaps and observed reads · " + skipped.join(", ")
          );
        }
        review = editor.previewReferences(
          {
            kind: "insert",
            axis: operation,
            before: operation === "row" ? 4 : 1,
            sheetId: "Sales",
            revision,
          },
          policy,
        );
        return review.moved + " stored cells move";
      });
    },
    commit() {
      attempt(() => {
        if (!review) throw Error("Preview first");
        editor.commitReferences(review.token);
        review = undefined;
        return "Committed";
      });
    },
    cancel() {
      cancel();
      refresh("Cancelled");
    },
    compete() {
      attempt(() => {
        const target = at("A1");
        const current = readStoredCell(editor.getWorkbook().sheets[0], target);
        editor.apply(state.revision, [
          { ...target, value: typeof current === "number" ? current + 1 : 1 },
        ]);
        return "A1 changed";
      });
    },
    undo() {
      cancel();
      attempt(() => {
        editor.undo();
        return "Undone";
      });
    },
    redo() {
      cancel();
      attempt(() => {
        editor.redo();
        return "Redone";
      });
    },
    dispose() {
      cancel();
      listeners.clear();
      calc.dispose();
    },
  };
}
/** Compare three insertion locations on fresh copies of the same column and one formula. */
export function insertionWorkload(rows: 200 | 50000 | 100000) {
  const workbook = createWorkbook([
    {
      id: "Sales",
      name: "Sales",
      cells: Array.from({ length: rows }, (_, row) => ({
        row,
        column: 1,
        value: row + 1,
      })),
    },
    { id: "Summary", name: "Summary", cells: [f("A1", "Sales!B" + rows)] },
  ]);
  const measurements = [0, rows / 2, rows - 1].map((before) => {
    const editor = createSpreadsheet({ workbook }),
      calc = createCalculation(editor);
    const start = performance.now(),
      p = editor.previewReferences({
        kind: "insert",
        revision: 0,
        axis: "row",
        before,
        sheetId: "Sales",
      }),
      ready = performance.now();
    editor.commitReferences(p.token);
    const end = performance.now();
    if (
      p.moved !== rows - before ||
      calc.read({ sheetId: "Summary", row: 0, column: 0 }) !== rows ||
      readStoredCell(editor.getWorkbook().sheets[0], {
        column: 1,
        row: before,
      }) !== undefined
    )
      throw Error("Invalid insertion");
    calc.dispose();
    return {
      before,
      moved: p.moved,
      previewMs: ready - start,
      commitMs: end - ready,
    };
  });
  return { scenario: "formula.insert", rows, measurements };
}
