import { formulaTokens, referenceAt, type Token } from "./formula-tokens.js";
import type { FormulaReference } from "./expression.js";

/**
 * A half-open UTF-16 interval in the unmodified draft, including its initial
 * equals sign. Reference color indices run from 0 to 5 in order of appearance.
 */
export type FormulaHighlight = Readonly<{
  start: number;
  end: number;
  kind:
    | "plain"
    | "operator"
    | "function"
    | "reference"
    | "number"
    | "string"
    | "error"
    | "boolean";
  color?: number;
}>;
type Kind = FormulaHighlight["kind"];
const empty: readonly FormulaHighlight[] = Object.freeze([]);

function draftReference(tokens: Token[], i: number) {
  try {
    return referenceAt(tokens, i);
  } catch (issue) {
    // Keep a valid first cell colored while the end of the range is
    // incomplete. Never relax the grammar for committed formulas.
    const colon = i + (tokens[i + 1]?.value === "!" ? 3 : 1);
    if (tokens[colon]?.value !== ":") throw issue;
    return referenceAt(tokens.slice(i, colon), 0);
  }
}

function key({ sheet, first, last = first }: FormulaReference, active: string) {
  const bounds = (a?: number, b?: number) =>
    a === undefined || b === undefined
      ? null
      : [Math.min(a, b), Math.max(a, b)];
  return JSON.stringify([
    (sheet ?? active).toUpperCase(),
    bounds(first.row, last.row),
    bounds(first.column, last.column),
  ]);
}

/**
 * Color a trusted formula draft without evaluating it or modifying its source.
 * Pass the presenter's current draft and intent. Literal text and input over
 * the source or token limit produce no spans. Unknown trailing input stays plain.
 * Give the active sheet name to share colors between local and qualified
 * addresses. Anchors, case and range direction do not affect the palette.
 *
 * @example
 * const spans = highlightFormula(presenter.getSnapshot(), "Sales");
 */
export function highlightFormula(
  { draft, formulaDraft }: Readonly<{ draft: string; formulaDraft: boolean }>,
  activeSheet = "",
): readonly FormulaHighlight[] {
  if (!formulaDraft || !draft.startsWith("=") || draft.length > 8193)
    return empty;
  let tokens: ReturnType<typeof formulaTokens>;
  try {
    tokens = formulaTokens(draft.slice(1), true);
  } catch {
    return empty;
  }
  const spans: FormulaHighlight[] = [];
  const colors = new Map<string, number>();
  let cursor = 0;
  function add(end: number, kind: Kind, color?: number) {
    if (end > cursor)
      spans.push(Object.freeze({ start: cursor, end, kind, color }));
    cursor = end;
  }
  add(1, "operator");
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i],
      raw = token.value,
      next = tokens[i + 1]?.value;
    add(token.start + 1, "plain");
    let kind: Kind = "plain";
    if (next === "(" && /^[a-z_][a-z0-9_.]*$/i.test(raw)) kind = "function";
    else if (raw[0] === '"') kind = "string";
    else if (raw[0] === "#") kind = "error";
    else if (/^(?:TRUE|FALSE)$/i.test(raw) && next !== "!") kind = "boolean";
    else if (/^[.\d]/.test(raw) && next !== ":") kind = "number";
    else if (/^[=!():,+*/^%&<>-]/.test(raw)) kind = "operator";
    else {
      try {
        const ref = draftReference(tokens, i);
        const id = key(ref, activeSheet);
        if (!colors.has(id)) colors.set(id, colors.size % 6);
        add(ref.end + 1, "reference", colors.get(id));
        while (tokens[i + 1]?.end <= ref.end) i++;
        continue;
      } catch {
        // A name like SU or an unfinished sheet qualifier is still being typed.
      }
    }
    add(token.end + 1, kind);
  }
  add(draft.length, "plain");
  return Object.freeze(spans);
}
