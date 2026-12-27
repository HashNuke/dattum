import { parseFormula, type Expression } from "@dattum/formulas";
import { resolve, type Area } from "@dattum/formulas/operations";
import type { FormulaCell } from "@dattum/formulas";
import {
  type Scalar,
  type Workbook,
  type Worksheet,
  blockIndex,
} from "./workbook.js";

// Read narrow rectangles directly. For broad/open ranges walk only populated
// rows and columns, skipping entire sparse blocks outside the requested span.
function* populated(sheet: Worksheet, { top, left, right, bottom }: Area) {
  const first = blockIndex(top),
    last = blockIndex(bottom);
  for (let i = first; i <= last; i++) {
    const block = sheet.blocks[i];
    if (!block) continue;
    const rows =
      bottom - top < 32
        ? Array.from({ length: bottom - top + 1 }, (_, j) => top + j)
        : Object.keys(block).map(Number);
    for (const row of rows) {
      if (row < top || row > bottom || !block[row]) continue;
      const line = block[row];
      if (right - left < 32) {
        for (let column = left; column <= right; column++)
          if (line[column] !== undefined) yield { row, column };
      } else
        for (const c in line) {
          const column = Number(c);
          if (column >= left && column <= right) yield { row, column };
        }
    }
  }
}
export type Value = Scalar | undefined;
export function error(error: string) {
  return Object.freeze({ error });
}
function numeric(v: Value) {
  if (typeof v === "object") return v;
  if (
    typeof v === "string" &&
    !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(v.trim())
  )
    return error("#VALUE!");
  const n = Number(v ?? 0);
  return Number.isFinite(n) ? n : error("#NUM!");
}
function finite(n: number) {
  return Number.isFinite(n) ? n : error("#NUM!");
}
function string(v: Value) {
  return typeof v === "boolean" ? String(v).toUpperCase() : String(v ?? "");
}
export function isComparison(op: string) {
  return ["=", "<>", "<", ">", "<=", ">="].includes(op);
}
// Conditional formatting needs comparison semantics without the arithmetic
// evaluator. Call only with an operator accepted by isComparison().
export function compare(op: string, a: Value, b: Value) {
  if (typeof a === "object") return a;
  if (typeof b === "object") return b;
  const normalize = (v: Value, other: Value) =>
    typeof v === "string"
      ? v.toUpperCase()
      : (v ??
        (typeof other === "string"
          ? ""
          : typeof other === "boolean"
            ? false
            : 0));
  const x = normalize(a, b),
    y = normalize(b, a);
  const rank = (v: unknown) =>
    typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2;
  const cmp =
    typeof x !== typeof y ? rank(x) - rank(y) : x === y ? 0 : x < y ? -1 : 1;
  return op === "="
    ? cmp === 0
    : op === "<>"
      ? cmp !== 0
      : op === "<"
        ? cmp < 0
        : op === ">"
          ? cmp > 0
          : op === ">="
            ? cmp >= 0
            : cmp <= 0;
}
export function binary(op: string, a: Value, b: Value): Scalar {
  if (typeof a === "object") return a;
  if (typeof b === "object") return b;
  if (op === "&") {
    const result = string(a) + string(b);
    return result.length > 32767 ? error("#VALUE!") : result;
  }
  if (isComparison(op)) return compare(op, a, b);
  const x = numeric(a),
    y = numeric(b);
  if (typeof x !== "number") return x;
  if (typeof y !== "number") return y;
  if (op === "/" && y === 0) return error("#DIV/0!");
  // Excel distinguishes an indeterminate zero power from a reciprocal
  // of zero. Test the coerced operands before JavaScript can yield 1 or infinity.
  if (op === "^" && x === 0 && y <= 0)
    return error(y === 0 ? "#NUM!" : "#DIV/0!");
  return finite(
    op === "+"
      ? x + y
      : op === "-"
        ? x - y
        : op === "*"
          ? x * y
          : op === "/"
            ? x / y
            : x ** y,
  );
}
type Context = {
  book: Workbook;
  sheetId: string;
  runtime: (area: Area) => void;
  remaining: number;
};
// Yield point reads to the iterative scheduler. Syntax depth is bounded separately
// from workbook chain length, so a long chain cannot exhaust the JS call stack.
export function* evaluate(
  node: Expression,
  ctx: Context,
  depth = 0,
): Generator<FormulaCell, Value, Value> {
  if (depth > 128 || --ctx.remaining < 0) return error("#LIMIT!");
  const sub = (n: Expression) => evaluate(n, ctx, depth + 1);
  if (node.kind === "literal") return node.value;
  if (node.kind === "reference") {
    const area = resolve(ctx.book, ctx.sheetId, node);
    if (!area) return error("#REF!");
    if (area.top !== area.bottom || area.left !== area.right)
      return error("#VALUE!");
    return yield { sheetId: area.sheetId, row: area.top, column: area.left };
  }
  if (node.kind === "unary") {
    const value = yield* sub(node.operand);
    // Unary plus preserves the scalar type. Leave blanks for the consuming
    // operator or the calculation scheduler to interpret at the cell boundary.
    if (node.op === "+") return value;
    const n = numeric(value);
    return typeof n !== "number" ? n : node.op === "-" ? -n : n / 100;
  }
  if (node.kind === "binary") {
    const left = yield* sub(node.left);
    if (typeof left === "object") return left;
    return binary(node.op, left, yield* sub(node.right));
  }
  const [test, yes, no] = node.args;
  if (node.name === "IF") {
    const v = yield* sub(test);
    if (typeof v === "object") return v;
    if (typeof v === "string" && !/^(true|false)$/i.test(v))
      return error("#VALUE!");
    const branch = (typeof v === "string" ? v.toUpperCase() === "TRUE" : v)
      ? yes
      : no;
    return branch ? yield* sub(branch) : false;
  }
  if (node.name === "INDIRECT") {
    const v = yield* sub(test);
    if (typeof v === "object") return v;
    if (typeof v !== "string") return error("#REF!");
    const ref = parseFormula(v).tree;
    if (ref?.kind !== "reference" || ref.last) return error("#REF!");
    const area = resolve(ctx.book, ctx.sheetId, ref);
    if (!area) return error("#REF!");
    ctx.runtime(area);
    return yield* sub(ref);
  }
  if (node.name !== "SUM") return error("#NAME?");
  let total = 0;
  for (const arg of node.args) {
    if (arg.kind === "reference") {
      const area = resolve(ctx.book, ctx.sheetId, arg);
      if (!area) return error("#REF!");
      const { sheetId, top, left } = area;
      const sheet = ctx.book.sheets.find((s) => s.id === sheetId)!;
      if (!arg.last) {
        const v = yield { sheetId, row: top, column: left };
        if (typeof v === "object") return v;
        if (typeof v === "number") total += v;
      } else {
        // Enumerate only stored coordinates for open rows and columns.
        for (const { row, column } of populated(sheet, area)) {
          if (--ctx.remaining < 0) return error("#LIMIT!");

          const v = yield { sheetId, row, column };
          if (typeof v === "object") return v;
          if (typeof v === "number") total += v;
        }
      }
    } else {
      const v = numeric(yield* sub(arg));
      if (typeof v !== "number") return v;
      total += v;
    }
  }
  return finite(total);
}
