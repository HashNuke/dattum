import {
  address,
  createCalculation,
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  parseAddress,
  readStoredCell,
  storedCells,
  type Worksheet,
  type Scalar,
  type StoredCell,
} from "@dattum/core";
import {
  copyFormula,
  createFormulaSheet,
  createFormulaReader,
  parseFormula,
} from "@dattum/formulas";
function display(value: Scalar | undefined) {
  return typeof value === "object" ? value.error : String(value ?? "");
}
const at = (s: string) => ({ sheetId: "sales", ...parseAddress(s) });
// This demonstration has one small sheet. Substitute the selected cell in a
// detached snapshot so a what-if calculation cannot change history or drafts.
function previewFormula(sheet: Worksheet, target: string, input: string) {
  if (!input.startsWith("=")) throw Error("Begin with =");
  const formula = input.slice(1);
  const parsed = parseFormula(formula);
  if (parsed.problem === "unsupported")
    throw Error("This function is unavailable in the preview.");
  if (parsed.problem) throw Error("Check the formula and try again.");
  const { row, column } = parseAddress(target);
  const cells = [...storedCells(sheet)].filter(
    (c) => c.row !== row || c.column !== column,
  );
  cells.push({ row, column, value: { formula } });
  const values = createFormulaReader({
    revision: 0,
    sheets: [createFormulaSheet({ id: sheet.id, name: sheet.name, cells })],
  });
  try {
    const result = display(values.read({ sheetId: sheet.id, row, column }));
    const references = parsed.references.map(({ start, end }) =>
      formula.slice(start, end),
    );
    return (
      target +
      " would show " +
      result +
      "." +
      (references.length ? " References " + references.join(", ") + "." : "")
    );
  } finally {
    values.dispose();
  }
}

/** Sales scenario with independent input and calculated-result controls. */
export function formulaModel() {
  const lines = [
    ["Region", "Product", "Units", "Price", "Amount", "Mixed"],
    ["East", "Tea", 2, 4.5, { formula: "C2*D2" }, { formula: "$C2*D$2" }],
    ["East", "Coffee", 1, 6, { formula: "C3*D3" }],
    ["West", "Tea", 3, 4.5, { formula: "C4*D4" }],
    ["West", "Coffee", 2, 6, { formula: "C5*D5" }],
    ["Total", undefined, undefined, undefined, { formula: "SUM(E2:E5)" }],
  ];
  const cells: StoredCell[] = [];
  lines.forEach((line, row) =>
    line.forEach((value, column) => {
      if (value !== undefined) cells.push({ row, column, value });
    }),
  );
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "sales", name: "Sales", cells }]),
  });
  const calculation = createCalculation(editor);
  const view = createWorkbookPresenter(editor);
  for (let column = 0; column < 6; column++)
    view.formatters.register({ sheetId: "sales", column }, ({ target }) => {
      if (!("row" in target)) return "";
      return display(calculation.read({ ...target, sheetId: "sales" }));
    });
  view.select(at("E2"));
  const listeners = new Set<() => void>();
  function snapshot(error = "", preview = "") {
    const { book, selection, revision } = view.getSnapshot();
    const value = readStoredCell(book.sheets[0], selection);
    const formula = typeof value === "object" && "formula" in value;
    const stats = calculation.stats();
    const busy = view.getSnapshot().mode !== "navigate";
    return {
      address: address(selection),
      busy,
      revision,
      source: formula ? "=" + value.formula : "",
      result: display(calculation.read({ ...selection, sheetId: "sales" })),
      stats,
      preview,
      error,
    };
  }
  let state = snapshot();
  function refresh(error = "", preview = "") {
    state = snapshot(error, preview);
    for (const notify of listeners) notify();
  }
  const release = view.subscribe(() => refresh());
  function attempt(fn: () => void) {
    if (state.busy) return;
    try {
      fn();
      refresh();
    } catch (e) {
      refresh(e instanceof Error ? e.message : "Cannot edit");
    }
  }
  function write(destination: string, formula: string) {
    const target = at(destination);
    editor.applyFormulas(state.revision, [{ ...target, formula }]);
    view.select(target);
  }
  return {
    view,
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    preview(input: string) {
      if (state.busy) return;
      try {
        refresh(
          "",
          previewFormula(editor.getWorkbook().sheets[0], state.address, input),
        );
      } catch (error) {
        refresh(
          error instanceof Error
            ? error.message
            : "Cannot preview this formula.",
        );
      }
    },
    clearPreview() {
      if (state.preview || state.error) refresh();
    },
    save(input: string) {
      attempt(() => {
        if (!input.startsWith("=")) throw Error("Begin with =");
        write(state.address, input.slice(1));
      });
    },
    units() {
      attempt(() => {
        editor.apply(state.revision, [{ ...at("C2"), value: 4 }]);
        view.select(at("E2"));
      });
    },
    cycle() {
      attempt(() => write("E2", "E6"));
    },
    copy() {
      attempt(() => {
        const value = readStoredCell(editor.getWorkbook().sheets[0], at("F2"));
        if (typeof value !== "object" || !("formula" in value))
          throw Error("F2 needs a formula");
        write("F3", copyFormula(value.formula, { row: 1, column: 0 }));
      });
    },
    undo() {
      editor.undo();
    },
    dispose() {
      release();
      calculation.dispose();
      view.dispose();
      listeners.clear();
    },
  };
}
/** Measure graph initialization and the first end-to-end single-input edit. */
export function calculateWorkload(
  rows: 200 | 50000 | 100000,
  mode: "chain" | "fanout" | "independent" | "unary",
) {
  // A correct unary chain preserves the leading zero through every cell.
  const unary = mode === "unary";
  function* cells(): Generator<StoredCell> {
    for (let row = 0; row < rows; row++) {
      if (mode === "independent" || row === 0)
        yield { row, column: 0, value: unary ? "01" : 1 };
      const input =
        mode === "independent"
          ? "A" + (row + 1)
          : (mode === "chain" || unary) && row
            ? "B" + row
            : "A1";
      yield {
        row,
        column: 1,
        value: { formula: unary ? "+" + input : input + "+1" },
      };
    }
  }
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ name: "Sales", id: "sales", cells: cells() }]),
  });
  const start = performance.now(),
    calc = createCalculation(editor),
    ready = performance.now();
  editor.apply(0, [{ ...at("A1"), value: unary ? "02" : 2 }]);
  const end = performance.now(),
    { evaluated } = calc.stats(),
    result = calc.read(at(mode === "independent" ? "B1" : "B" + rows));
  calc.dispose();
  if (
    result !== (unary ? "02" : mode === "chain" ? rows + 2 : 3) ||
    evaluated !== (mode === "independent" ? 1 : rows)
  )
    throw Error("Incorrect recalculation");
  return {
    scenario: "formula." + mode,
    rows,
    buildMs: ready - start,
    editMs: end - ready,
    evaluated,
    result,
  };
}
