import { formulaTokens, referenceAt, bad, limit } from "./formula-tokens.js";
import type { Scalar, StoredValue } from "./workbook.js";

/** A zero-based A1 endpoint. Whole rows omit column and whole columns omit row. */
export type ReferencePoint = Readonly<{
  row?: number;
  column?: number;
  fixedRow: boolean;
  fixedColumn: boolean;
}>;
/** A single static occurrence, including an optional decoded sheet name.
 * Offsets are half-open UTF-16 indices into the stored formula without '='.
 */
export type FormulaReference = Readonly<{
  kind: "reference";
  start: number;
  end: number;
  sheet?: string;
  first: ReferencePoint;
  last?: ReferencePoint;
}>;
/** Syntax tree for local calculation. A call may name an unsupported function. */
export type Expression =
  | FormulaReference
  | Readonly<{ kind: "literal"; value: Scalar }>
  | Readonly<{ kind: "unary"; op: string; operand: Expression }>
  | Readonly<{
      kind: "binary";
      op: string;
      left: Expression;
      right: Expression;
    }>
  | Readonly<{ kind: "call"; name: string; args: readonly Expression[] }>;
/** Retain exact source even if the bounded parser cannot interpret the expression. */
export type ParsedFormula = Readonly<{
  source: string;
  tree?: Expression;
  references: readonly FormulaReference[];
  problem?: "unsupported" | "syntax" | "limit";
}>;
const priority = new Map([
  ["=", 1],
  ["<>", 1],
  ["<", 1],
  [">", 1],
  ["<=", 1],
  [">=", 1],
  ["&", 2],
  ["+", 3],
  ["-", 3],
  ["*", 4],
  ["/", 4],
  ["^", 5],
  ["%", 6],
]);
/** Parse an expression without executing it. Limits are 8192 source units,
 * 2048 tokens and 128 nested calls to the precedence parser.
 */
export function parseFormula(source: string): ParsedFormula {
  const references: FormulaReference[] = [];
  let unsupported = false;
  try {
    const tokens = formulaTokens(source);
    let at = 0;
    function peek(n = 0) {
      return tokens[at + n]?.value ?? "";
    }
    function take() {
      return tokens[at++] ?? bad();
    }
    function accept(s: string) {
      if (peek() !== s) return false;
      at++;
      return true;
    }
    function reference(): FormulaReference {
      const ref = referenceAt(tokens, at - 1);
      while (tokens[at] && tokens[at].end <= ref.end) at++;
      references.push(ref);
      return ref;
    }
    function atom(depth: number): Expression {
      const token = take(),
        raw = token.value,
        name = raw.toUpperCase();
      if (raw === "+" || raw === "-")
        return Object.freeze({
          kind: "unary",
          op: raw,
          operand: parse(7, depth + 1),
        });
      if (raw === "(") {
        const expr = parse(1, depth + 1);
        if (!accept(")")) bad();
        return expr;
      }
      if (peek() === "!" || peek() === ":") return reference();
      if (/^[A-Z_][A-Z_0-9.]*$/.test(name) && accept("(")) {
        const args: Expression[] = [];
        if (peek() !== ")")
          do {
            args.push(parse(1, depth + 1));
          } while (accept(","));
        if (!accept(")")) bad();
        if (!["IF", "SUM", "INDIRECT"].includes(name)) unsupported = true;
        else if (
          (name === "SUM" && args.length === 0) ||
          (name === "IF" && (args.length < 2 || args.length > 3)) ||
          (name === "INDIRECT" && args.length !== 1)
        )
          bad();
        return Object.freeze({ kind: "call", name, args: Object.freeze(args) });
      }
      let value: Scalar;
      if (raw.startsWith('"')) value = raw.slice(1, -1).replaceAll('""', '"');
      else if (raw.startsWith("#")) value = Object.freeze({ error: name });
      else if (name === "TRUE" || name === "FALSE") value = name === "TRUE";
      else if (/^[.\d]/.test(raw)) {
        value = Number(raw);
        if (!Number.isFinite(value)) bad();
      } else return reference();
      return Object.freeze({ kind: "literal", value });
    }
    function parse(min: number, depth: number): Expression {
      if (depth > 128) limit();
      let left = atom(depth);
      // Operators of equal precedence associate left, including exponentiation.
      while ((priority.get(peek()) ?? 0) >= min) {
        const op = take().value;
        left =
          op === "%"
            ? Object.freeze({ kind: "unary", op, operand: left })
            : Object.freeze({
                kind: "binary",
                op,
                left,
                right: parse(priority.get(op)! + 1, depth + 1),
              });
      }
      return left;
    }
    const tree = parse(1, 0);
    if (at !== tokens.length) bad();
    return Object.freeze({
      source,
      tree,
      references: Object.freeze(references),
      problem: unsupported ? ("unsupported" as const) : undefined,
    });
  } catch (error) {
    return Object.freeze({
      source,
      references: Object.freeze([]),
      problem:
        error instanceof RangeError ? ("limit" as const) : ("syntax" as const),
    });
  }
}
/** Inspect storage without inferring formula intent from literal text or trusting cached values. */
export function inspectExpression(
  value: StoredValue | undefined,
  revision: number,
) {
  if (typeof value !== "object" || !("formula" in value))
    return Object.freeze({ kind: "literal" as const, value });
  return Object.freeze({
    kind: "formula" as const,
    expression: parseFormula(value.formula),
    cached: value.cached,
    cache:
      value.cached === undefined
        ? ("missing" as const)
        : revision
          ? ("stale" as const)
          : ("unverified" as const),
  });
}

// Count actual dynamic calls, including unobserved IF branches. A text token
// that happens to spell INDIRECT must not affect coverage or edit warnings.
export function dynamicCalls(parsed: ParsedFormula) {
  const stack = parsed.tree ? [parsed.tree] : [];
  let dynamic = 0;
  while (stack.length) {
    const node = stack.pop()!;
    if (node.kind === "binary") stack.push(node.left, node.right);
    if (node.kind === "unary") stack.push(node.operand);
    if (node.kind === "call") {
      if (node.name === "INDIRECT") dynamic++;
      stack.push(...node.args);
    }
  }
  return dynamic;
}
