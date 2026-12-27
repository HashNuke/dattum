import { isDeepStrictEqual } from "node:util";
import {
  address,
  parseAddress,
  type Scalar,
  type StoredValue,
} from "@dattam/core";
import { compare, observe, type Projection, type Reading } from "./scoring.js";
import type { Scenario } from "./grid.js";

export type Input = Projection & { unmodelled: boolean };
type Projected = Input["sheets"][number];
const formula = (
  v: StoredValue | undefined,
): v is Extract<StoredValue, { formula: string }> =>
  typeof v === "object" && "formula" in v;

/** Compare the cell inputs conservatively. Ignore caches and spill values,
 * retain both array bounds and the exact expanded A1 formula text. */
function sheetIndex(sheet: Projected) {
  const outputs = new Set([
    ...sheet.followers,
    ...sheet.arrays.map((r) => r.split(":")[0]),
  ]);
  const multi = new Set(sheet.followers);
  for (const range of sheet.arrays) {
    const [first, last] = range.split(":");
    if (last && first !== last) multi.add(first);
  }
  const cells = new Map(sheet.cells);
  const inputs = new Map<string, StoredValue>();
  for (const [ref, value] of cells) {
    if (formula(value)) inputs.set(ref, { formula: value.formula });
    else if (!outputs.has(ref)) inputs.set(ref, value);
  }
  return {
    cells,
    outputs,
    multi,
    projection: { inputs, arrays: new Set(sheet.arrays), outputs },
  };
}
function index(book: Input) {
  return new Map(book.sheets.map((s) => [s.name, sheetIndex(s)]));
}
type Sheets = ReturnType<typeof index>;

function relation(a: Input, b: Input, before: Sheets, after: Sheets) {
  if (
    a.dateSystem !== b.dateSystem ||
    !isDeepStrictEqual([...before.keys()], [...after.keys()])
  )
    return "changed";
  for (const [name, sheet] of before) {
    if (!isDeepStrictEqual(sheet.projection, after.get(name)?.projection))
      return "changed";
  }
  return a.unmodelled === false && b.unmodelled === false
    ? "same"
    : "uncertain";
}

/** These exact boundaries come from POI's three pinned XSSF test classes
 * and their end markers. No inference from nearby values or formula caches. */
function literalRef(layout: string, sheets: Sheets, { sheet, ref }: Scenario) {
  const table = sheets.get(sheet);
  if (!table) return;
  const { row, column } = parseAddress(ref);
  const n = row + 1;
  const marker = (cell: string) => {
    const v = table.cells.get(cell);
    return typeof v === "string" && v.length > 0;
  };
  if (layout === "multisheet") {
    if (
      sheet === "test" &&
      column === 3 &&
      n >= 11 &&
      n < 14 &&
      marker("A" + n) &&
      marker("B" + n)
    )
      return "C" + n;
    return;
  }
  if (sheets.keys().next().value !== sheet) return;
  if (layout === "eval" && column >= 3 && marker("B" + n)) {
    if (
      (n >= 23 && n < 91 && (n - 23) % 4 === 0) ||
      (n >= 96 && n < 1504 && (n - 96) % 4 === 0)
    )
      return address({ column, row: row + 1 });
  }
  if (layout === "matrix" && n >= 2 && n < 138 && column >= 7 && column <= 9) {
    const offset = (n - 2) % 4;
    if (offset < 3 && marker("A" + (n - offset)))
      return address({ row, column: column + 3 });
  }
}

function evidence(layout: string, sheets: Sheets, row: Scenario) {
  const table = sheets.get(row.sheet);
  const owner = table?.cells.get(row.ref);
  if (!table || !formula(owner)) return { source: "missing" as const };
  if (layout === "cache")
    return owner.cached === undefined
      ? { source: "missing" as const }
      : { source: "cache" as const, value: owner.cached };
  const cell = literalRef(layout, sheets, row);
  if (!cell) return { source: "layout" as const };
  const value = table.cells.get(cell);
  if (formula(value) || table.outputs.has(cell))
    return { source: "computed" as const };
  if (value === undefined) return { source: "missing" as const };
  return { source: "literal" as const, value, cell };
}

/** The GRID JSON uses the same representation for a string and an error.
 * Only accept a typed Excel answer if the independent XML agrees with it. */
export function recorded(
  value: StoredValue | undefined,
  caseValue: Scenario["excelValue"],
) {
  if (!formula(value) || value.cached === undefined) return;
  const cached = value.cached;
  if ((typeof cached === "object" ? cached.error : cached) === caseValue)
    return cached;
}

export function difference(actual?: Scalar, expected?: Scalar) {
  if (actual === undefined || expected === undefined) return "unverified";
  return compare(actual, expected);
}
export function grade(reading: Reading, expected?: Scalar) {
  if (expected === undefined) return "unverified";
  if (reading.state === "value") return difference(reading.value, expected);
  return reading.reason === "spill" ? "array" : reading.reason;
}

/** Preserve every disagreement, even when the user's engine agrees with
 * one of two conflicting answers. No file-load or Excel pass rate is added. */
export function inspectPair(
  layout: string,
  original: Input,
  saved: Input,
  rows: Scenario[],
) {
  const eligible = rows.filter((c) => !c.skip);
  const before = index(original),
    after = index(saved);
  const inputs = relation(original, saved, before, after);
  const historical = observe(original, eligible, saved);
  const converted = observe(saved, eligible, original);
  const positions = new Set(rows.map((r) => JSON.stringify([r.sheet, r.ref])));
  let extra = 0;
  for (const [name, sheet] of before)
    for (const [ref, value] of sheet.cells)
      if (formula(value) && !positions.has(JSON.stringify([name, ref])))
        extra++;
  const cases = eligible.map((row, i) => {
    const left = before.get(row.sheet),
      right = after.get(row.sheet);
    const a = left?.cells.get(row.ref),
      b = right?.cells.get(row.ref);
    const expression =
      !formula(a) || !formula(b)
        ? ("missing" as const)
        : a.formula === b.formula
          ? ("same" as const)
          : ("changed" as const);
    // Scalar caches and literal neighbors remain evidence even when
    // calculation is blocked. Never score a multi-cell range by its anchor.
    const array =
      left?.multi.has(row.ref) || right?.multi.has(row.ref)
        ? ("multi" as const)
        : left?.outputs.has(row.ref) || right?.outputs.has(row.ref)
          ? ("single" as const)
          : ("none" as const);
    const source = evidence(layout, before, row);
    const excel = recorded(b, row.excelValue);
    const other = source.cell && right?.cells.get(source.cell);
    const literal = source.cell
      ? difference(
          formula(other) || right?.outputs.has(source.cell) ? undefined : other,
          source.value,
        )
      : "none";
    const preserved = literal === "none" || literal === "exact";
    return {
      source: source.source,
      array,
      inputs,
      formula: expression,
      literal,
      history:
        array === "multi"
          ? "array"
          : difference(formula(a) ? a.cached : undefined, excel),
      excel: array === "multi" ? "array" : difference(excel, source.value),
      native: array !== "none" ? "array" : grade(historical[i], source.value),
      converted:
        array !== "none"
          ? "array"
          : grade(converted[i], preserved ? source.value : undefined),
      convertedExcel: array !== "none" ? "array" : grade(converted[i], excel),
    } as const;
  });
  return { extra, cases };
}
