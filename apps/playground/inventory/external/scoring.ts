import { isDeepStrictEqual } from "node:util";
import {
  address,
  createCalculation,
  createWorkbook,
  createWorkbookEditor,
  parseAddress,
  parseFormula,
  readStoredCell,
  storedCells,
  type Scalar,
  type StoredValue,
  type Workbook,
} from "@dattum/core";
import type { Scenario } from "./grid.js";

/** Only data needed to build a second, independent input. No competing
 * implementation's formula parser or answer enters this representation. */
export type Projection = {
  dateSystem: 1900 | 1904;
  sheets: {
    name: string;
    cells: [string, StoredValue][];
    arrays: string[];
    followers: string[];
  }[];
};
type Value = Scalar | undefined;

/** Typed equality is the primary measurement. Report the extra matches from
 * GRID v1's absolute, relative and blank-string rules separately. */
export function compare(actual: Value, expected: Value) {
  if (actual === expected) return "exact";
  if (typeof actual === "object" && typeof expected === "object")
    return actual.error === expected.error ? "exact" : "error";
  if ((actual ?? "") === "" && (expected ?? "") === "") return "tolerance";
  if (typeof actual !== typeof expected) return "type";
  if (typeof actual === "number" && typeof expected === "number") {
    const d = Math.abs(actual - expected);
    if (d < 5e-8 || d < 5e-8 * Math.hypot(actual, expected)) return "tolerance";
  }
  return "value";
}
const formula = (
  v: StoredValue | undefined,
): v is Extract<StoredValue, { formula: string }> =>
  typeof v === "object" && "formula" in v;
const changed = (v: Scalar) => (typeof v === "boolean" ? -900000007 : true);
/** Reconstruct the diagnostic worksheet from XML. An alternate input changes
 * the types of all saved formula and spill answers, including helper cells. */
export function workbook(view: Projection, alternate = false) {
  return createWorkbook(
    view.sheets.map(({ name, cells, followers }, i) => {
      const outputs = new Set(followers);
      return {
        id: String(i),
        name,
        cells: cells.map(([ref, value]) => {
          if (alternate) {
            if (formula(value) && value.cached !== undefined)
              value = { formula: value.formula, cached: changed(value.cached) };
            else if (!formula(value) && outputs.has(ref))
              value = changed(value);
          }
          return { ...parseAddress(ref), value };
        }),
      };
    }),
    view.dateSystem,
  );
}

type Sheet = Projection["sheets"][number];
function index(sheet: Sheet) {
  return {
    ...sheet,
    cells: new Map(sheet.cells),
    outputs: new Set([
      ...sheet.followers,
      ...sheet.arrays.map((r) => r.split(":")[0]),
    ]),
    spill: new Set([
      ...sheet.followers,
      ...sheet.arrays
        .filter((r) => r.includes(":") && r.split(":")[0] !== r.split(":")[1])
        .map((r) => r.split(":")[0]),
    ]),
    ranges: new Set(sheet.arrays),
  };
}
type Reference = Map<string, ReturnType<typeof index>>;
/** A parsed reference can still require unsupported implicit intersection.
 * Returning the same generic error as Excel does not verify that behavior. */
function problem(source: string) {
  const parsed = parseFormula(source);
  if (parsed.problem || !parsed.tree) return parsed.problem ?? "syntax";
  const pending = [parsed.tree];
  while (pending.length) {
    const node = pending.pop()!;
    if (node.kind === "reference") {
      const { first, last } = node;
      if (
        last &&
        (first.row === undefined ||
          first.column === undefined ||
          first.row !== last.row ||
          first.column !== last.column)
      )
        return "unsupported";
    }
    if (node.kind === "binary") pending.push(node.left, node.right);
    if (node.kind === "unary") pending.push(node.operand);
    if (node.kind === "call") {
      const [input] = node.args;
      if (
        node.name === "INDIRECT" &&
        input.kind === "literal" &&
        typeof input.value === "string"
      ) {
        const target = parseFormula(input.value).tree;
        if (target?.kind === "reference" && target.last) return "unsupported";
      }
      for (const arg of node.args)
        if (node.name !== "SUM" || arg.kind !== "reference") pending.push(arg);
    }
  }
}

const blocked = { error: "#DATTAM-UNVERIFIED!" };
/** Replace unsupported owners with a dedicated error so ordinary, range
 * and dynamic reads cannot mistake their evaluator fallback for Excel's
 * result. A lazy branch that never reads the owner remains independent. */
function calculate(source: Workbook, reference: Reference, cases: Scenario[]) {
  const book = createWorkbook(
    source.sheets.map(({ id, name }, i) => {
      const sheet = reference.get(name);
      const cells = [];
      for (const { row, column, value } of storedCells(source.sheets[i])) {
        if (sheet?.outputs.has(address({ row, column }))) continue;
        let clean = value;
        if (formula(value))
          clean = problem(value.formula) ? blocked : { formula: value.formula };
        cells.push({ row, column, value: clean });
      }
      // Include empty spill children too. Treating them as blanks gives
      // formulas such as A2+1 a plausible but unverified numeric answer.
      for (const ref of sheet?.outputs ?? [])
        cells.push({ ...parseAddress(ref), value: blocked });
      return { id, name, cells };
    }),
    source.dateSystem,
  );
  const engine = createCalculation(createWorkbookEditor(book));
  try {
    const values = cases.map(({ sheet, ref }) => {
      const target = book.sheets.find((s) => s.name === sheet);
      return (
        target && engine.read({ ...parseAddress(ref), sheetId: target.id })
      );
    });
    return { book, values };
  } finally {
    engine.dispose();
  }
}

/** Verify every worksheet and input before giving the file route credit.
 * Cached outputs and the representation of unverified spills are excluded. */
function identicalInputs(
  book: Workbook,
  reference: Reference,
  dateSystem: number,
) {
  return (
    book.dateSystem === dateSystem &&
    book.sheets.length === reference.size &&
    book.sheets.every((sheet, i) => {
      const expected = reference.get(sheet.name);
      if (!expected || [...reference.keys()][i] !== sheet.name) return false;
      let found = 0;
      for (const { row, column, value } of storedCells(sheet)) {
        const ref = address({ row, column });
        if (expected.outputs.has(ref)) continue;
        found++;
        const target = expected.cells.get(ref);
        if (
          formula(value)
            ? !formula(target) || value.formula !== target.formula
            : !isDeepStrictEqual(value, target)
        )
          return false;
      }
      return (
        found ===
        [...expected.cells.keys()].filter((k) => !expected.outputs.has(k))
          .length
      );
    })
  );
}

type Imports = [] | [Workbook, Workbook];
type Unavailable =
  | "array"
  | "spill"
  | "missing"
  | "formula"
  | "inputs"
  | "dependency"
  | NonNullable<ReturnType<typeof problem>>;
export type Reading =
  | { state: "value"; value: Scalar }
  | { state: "unverified"; reason: Unavailable };
const unavailable = (reason: Unavailable): Reading => ({
  state: "unverified",
  reason,
});

/** Evaluate two copies, including the independent changed-cache control.
 * No comparison is possible until a specific address produced a typed value. */
function measurements(
  view: Projection,
  cases: Scenario[],
  reference: Reference,
  imports: Imports,
) {
  const source = imports[0] ?? workbook(view);
  const control = imports[1] ?? workbook(view, true);
  const original = calculate(source, reference, cases);
  const alternate = calculate(control, reference, cases);
  const same = identicalInputs(source, reference, view.dateSystem);
  if (
    !isDeepStrictEqual(original, alternate) ||
    same !== identicalInputs(control, reference, view.dateSystem)
  )
    throw Error("Control affected calculation inputs or answers");
  return cases.map(({ sheet, ref }, i): Reading => {
    const expected = reference.get(sheet);
    if (expected?.spill.has(ref)) return unavailable("spill");
    if (expected?.outputs.has(ref)) return unavailable("array");
    const target = expected?.cells.get(ref);
    if (!formula(target)) return unavailable("missing");
    const loaded = source.sheets.find((s) => s.name === sheet);
    const value = loaded && readStoredCell(loaded, parseAddress(ref));
    if (!formula(value)) return unavailable("missing");
    if (value.formula !== target.formula) return unavailable("formula");
    if (!same) return unavailable("inputs");
    const why = problem(value.formula);
    if (why) return unavailable(why);
    const answer = original.values[i];
    if (answer === undefined) return unavailable("missing");
    if (typeof answer === "object" && answer.error === blocked.error)
      return unavailable("dependency");
    return { state: "value", value: answer };
  });
}

/** Independent diagnostics for selected addresses, without consulting any
 * saved answers. A spill child present in only one projection must not turn
 * into an ordinary blank or literal in the other calculation. */
export function observe(
  view: Projection,
  rows: Scenario[],
  other?: Projection,
) {
  const reference = new Map(view.sheets.map((s) => [s.name, index(s)]));
  for (const sheet of other?.sheets ?? []) {
    const match = reference.get(sheet.name);
    if (!match) continue;
    const foreign = index(sheet);
    for (const output of foreign.outputs) match.outputs.add(output);
    for (const cell of foreign.spill) match.spill.add(cell);
  }
  return measurements(view, rows, reference, []);
}

/** Score eligible addresses only. The optional pair of workbooks is the
 * actual reader route. Otherwise both inputs are reconstructed independently.
 * Refuse a measurement if changed stored answers affect calculated values. */
export function assess(
  view: Projection,
  rows: Scenario[],
  ...imports: Imports
) {
  const reference = new Map(view.sheets.map((s) => [s.name, index(s)]));
  for (const row of rows)
    if (
      row.spill &&
      (row.ref !== row.spill.excelRange.split(":")[0] ||
        !reference.get(row.sheet)?.ranges.has(row.spill.excelRange))
    )
      throw Error("Spill range disagrees with the reference");
  const cases = rows.filter((c) => !c.skip);
  const readings = measurements(view, cases, reference, imports);
  return cases.map(({ sheet, ref, excelValue }, i) => {
    const expected = reference.get(sheet);
    if (expected?.spill.has(ref)) return "spill";
    if (expected?.outputs.has(ref)) return "array";
    const target = expected?.cells.get(ref);
    if (!formula(target) || target.cached === undefined) return "reference";
    // The pinned JSON encodes errors and text identically. Let Excel's
    // cell type disambiguate them only when their representations agree.
    const cache = target.cached;
    const agreement = compare(
      typeof cache === "object" ? cache.error : cache,
      excelValue ?? undefined,
    );
    if (agreement !== "exact") return "reference";
    const reading = readings[i];
    return reading.state === "value"
      ? compare(reading.value, cache)
      : reading.reason;
  });
}
export type Outcome = ReturnType<typeof assess>[number];
