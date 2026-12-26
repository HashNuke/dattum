import {
  appearanceAt,
  internAppearance,
  type CellAppearance,
} from "./appearance.js";
import {
  parseFormula,
  type Expression,
  type ReferencePoint,
} from "./expression.js";
import { compare, isComparison } from "./evaluate.js";
import type { FormulaCell } from "./references.js";
import { readStoredCell, checkPosition, type Workbook } from "./workbook.js";
import type { WorksheetWindow } from "./worksheet.js";

/** Comparison anchored to the range's top left. Earlier rules have higher priority. */
export type ConditionalRule = WorksheetWindow &
  Readonly<{
    sheetId: string;
    expression: string;
    appearance: CellAppearance;
    stop?: boolean;
  }>;
export type Conditions = readonly ConditionalRule[];
export const emptyConditions: Conditions = Object.freeze([]);
const parsed = new WeakMap<
  ConditionalRule,
  Extract<Expression, { kind: "binary" }>
>();
// Comparisons accept only local, single-cell references. Use the same
// displacement for far-corner validation and each rendered operand.
function position(p: ReferencePoint, row: number, column: number) {
  return {
    row: p.row! + (p.fixedRow ? 0 : row),
    column: p.column! + (p.fixedColumn ? 0 : column),
  };
}
function comparison(rule: ConditionalRule) {
  const saved = parsed.get(rule);
  if (saved) return saved;
  const { tree, problem, references } = parseFormula(rule.expression);
  if (
    problem ||
    tree?.kind !== "binary" ||
    !isComparison(tree.op) ||
    tree.left.kind !== "reference" ||
    !["literal", "reference"].includes(tree.right.kind) ||
    references.some(
      (r) =>
        r.sheet !== undefined ||
        r.last ||
        r.first.row === undefined ||
        r.first.column === undefined,
    )
  )
    throw Error("Unsupported conditional comparison");
  for (const ref of references)
    checkPosition(position(ref.first, rule.rows - 1, rule.columns - 1));
  parsed.set(rule, tree);
  return tree;
}
export function checkConditions(book: Workbook, input: Conditions) {
  if (!Array.isArray(input) || input.length > 32)
    throw Error("Expected up to 32 conditional rules");
  const pool = new Map<string, CellAppearance>(),
    result: ConditionalRule[] = [];
  for (let i = 0, length = input.length; i < length; i++) {
    const {
      sheetId,
      row,
      column,
      rows,
      columns,
      expression,
      appearance,
      stop,
    }: ConditionalRule = input[i];
    if (
      !book.sheets.some((s) => s.id === sheetId) ||
      ![row, column, rows, columns].every(Number.isInteger) ||
      row < 0 ||
      column < 0 ||
      rows < 1 ||
      columns < 1 ||
      row + rows > 1048576 ||
      column + columns > 16384 ||
      typeof expression !== "string" ||
      expression.length > 256 ||
      !appearance ||
      (stop !== undefined && typeof stop !== "boolean")
    )
      throw Error("Invalid conditional rule");
    const rule = Object.freeze({
      sheetId,
      row,
      column,
      rows,
      columns,
      expression,
      appearance: internAppearance(appearance, pool)!,
      ...(stop === undefined ? {} : { stop }),
    });
    comparison(rule);
    result.push(rule);
  }
  return Object.freeze(result);
}
/**
 * Evaluate applicable rules at a stored cell. Returns the resolved appearance
 * and zero-based matching and failed rule indices. Formula caches are never
 * used as inputs. An unavailable or errored operand skips that rule.
 */
export function conditionalStyle(book: Workbook, at: FormulaCell) {
  const matches: number[] = [],
    errors: number[] = [];
  let appearance = appearanceAt(book, at);
  const sheet = book.sheets.find((s) => s.id === at.sheetId);
  if (!sheet) throw Error("Unknown sheet");
  readStoredCell(sheet, at);
  for (const [index, r] of (book.conditions ?? emptyConditions).entries()) {
    if (
      r.sheetId !== at.sheetId ||
      at.row < r.row ||
      at.row >= r.row + r.rows ||
      at.column < r.column ||
      at.column >= r.column + r.columns
    )
      continue;
    const tree = comparison(r);
    const operand = (node: Expression) => {
      if (node.kind === "literal") return node.value;
      if (node.kind !== "reference") throw Error("Invalid comparison");
      const v = readStoredCell(
        sheet,
        position(node.first, at.row - r.row, at.column - r.column),
      );
      return typeof v === "object" && "formula" in v ? { error: "#N/A" } : v;
    };
    const value = compare(tree.op, operand(tree.left), operand(tree.right));
    if (typeof value === "object") errors.push(index);
    if (value === true) {
      matches.push(index);
      if (r.stop) break;
    }
  }
  if (matches.length) {
    const combined = { ...appearance };
    for (let i = matches.length - 1; i >= 0; i--)
      Object.assign(combined, book.conditions![matches[i]].appearance);
    appearance = Object.freeze(combined);
  }
  return { matches, errors, appearance };
}
