import {
  address,
  columnName,
  createWorkbook,
  createSpreadsheet,
  createCalculation,
  parseAddress,
  readStoredCell,
  type StoredCell,
  type DependencyPage,
} from "@dattam/core";
const at = (s: string) => ({ ...parseAddress(s), sheetId: "sales" });
const f = (s: string, formula: string) => ({ ...at(s), value: { formula } });

/** B5 appears twice as a point, inside a rectangle and inside an entire column. */
export function dependencyModel() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: [
          { ...at("A1"), value: "C5" },
          f("A2", "INDIRECT(A1)"),
          { ...at("B5"), value: 3 },
          { ...at("C5"), value: 8 },
          f("D2", "$B$5+B5"),
          f("D3", "SUM(B2:B10)"),
          f("D4", "SUM(B:B)"),
          f("E1", "D2+1"),
        ],
      },
    ]),
  });
  const calc = createCalculation(editor),
    inspector = calc.dependencies();
  let area = "B5",
    downstream = false;
  const listeners = new Set<() => void>();
  function snapshot() {
    const revision = editor.getChangeRevision();
    let page: DependencyPage | undefined,
      error = "";
    try {
      page = inspector.dependents({
        area,
        downstream,
        revision,
        sheetId: "sales",
        limit: 100,
      });
    } catch {
      error = "Enter a cell, range or column such as B:B";
    }
    const owners = [
      ...new Set(page?.matches.map((m) => address(m.owner))),
    ].sort();
    const lines =
      page?.matches.map(
        (m) =>
          m.path.map(address).join(" → ") +
          " · " +
          (m.token ?? "observed target") +
          (m.start !== undefined ? " [" + m.start + ", " + m.end + ")" : ""),
      ) ?? [];
    const sheet = editor.getWorkbook().sheets[0];
    const rows = Array.from({ length: 6 }, (_, row) =>
      Array.from({ length: 5 }, (_, column) => {
        const point = { row, column, sheetId: "sales" },
          label = address(point);
        const value = calc.read(point),
          stored = readStoredCell(sheet, point);
        return {
          label,
          highlight: owners.includes(label),
          text: typeof value === "object" ? value.error : String(value ?? ""),
          source:
            typeof stored === "object" && "formula" in stored
              ? "=" + stored.formula
              : "",
        };
      }),
    );
    return {
      revision,
      area,
      downstream,
      owners,
      lines,
      error,
      rows,
      headers: Array.from({ length: 5 }, (_, i) => columnName(i)),
      incomplete: page?.incomplete,
      cycle: page?.cycle,
      truncated: page?.truncated,
    };
  }
  let state = snapshot();
  function refresh() {
    state = snapshot();
    for (const fn of listeners) fn();
  }
  const stop = editor.subscribe(refresh);
  return {
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    query(input: string, follow: boolean) {
      area = input;
      downstream = follow;
      refresh();
    },
    target(value: string) {
      editor.apply(state.revision, [{ ...at("A1"), value }]);
    },
    dispose() {
      stop();
      calc.dispose();
      listeners.clear();
    },
  };
}
/** Measure packed index construction, warm lookup, enumeration and a dynamic retarget. */
export function dependencyWorkload(rows: 200 | 50000 | 100000) {
  function* cells(): Generator<StoredCell> {
    for (let row = 0; row < rows; row++)
      yield { row, column: 3, value: { formula: "B" + (row + 1) + "+1" } };
    yield { ...at("A1"), value: "C5" };
    yield f("A2", "INDIRECT(A1)");
  }
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ name: "Sales", id: "sales", cells: cells() }]),
  });
  const calc = createCalculation(editor);
  const start = performance.now(),
    inspector = calc.dependencies();
  const read = (area: string, cursor?: symbol) =>
    inspector.dependents({
      area,
      revision: editor.getChangeRevision(),
      sheetId: "sales",
      limit: 100,
      cursor,
    });
  const initial = read("B5");
  const built = performance.now();
  const point = read("B5").matches.length,
    found = performance.now();
  const rectangle = read("B2:B10").matches.length,
    rect = performance.now();
  let page = read("B:B"),
    whole = page.matches.length;
  const first = performance.now();
  while (page.cursor) {
    page = read("B:B", page.cursor);
    whole += page.matches.length;
  }
  const done = performance.now();
  editor.apply(0, [{ ...at("A1"), value: "B5" }]);
  const changed = performance.now();
  const observed = read("B5").matches.filter(
    (m) => m.kind === "runtime",
  ).length;
  const refreshed = performance.now();
  calc.dispose();
  if (
    initial.matches.length !== 1 ||
    point !== 1 ||
    rectangle !== 9 ||
    whole !== rows ||
    observed !== 1
  )
    throw Error("Invalid index");
  return {
    scenario: "dependency.lookup" as const,
    rows,
    buildMs: built - start,
    pointMs: found - built,
    rectangleMs: rect - found,
    firstPageMs: first - rect,
    enumerateMs: done - rect,
    editMs: changed - done,
    refreshMs: refreshed - changed,
    point,
    rectangle,
    whole,
    observed,
  };
}
