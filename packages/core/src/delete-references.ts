import { parseFormula } from "@dattum/formulas";
import {
  dynamicCalls,
  resolve,
  transformReference,
} from "@dattum/formulas/operations";
import type { Workbook } from "./workbook.js";

/** Whole rows or columns of the named worksheet. The start is zero-based
 * and count includes every blank line within the selection. */
export type LineDeletion = Readonly<{
  sheetId: string;
  axis: "row" | "column";
  start: number;
  count: number;
}>;

/** Map an inclusive interval through a validated cut. Preserve the order of
 * reversed ranges. Dropping the low endpoint leaves the next survivor at
 * start, while dropping the high endpoint leaves the last at start - 1. */
export function survivingSpan(
  first: number,
  last: number,
  { start, count }: Pick<LineDeletion, "start" | "count">,
): [number, number] | undefined {
  const low = Math.min(first, last),
    high = Math.max(first, last);
  if (high < start) return [first, last];
  const left = low < start ? low : Math.max(start, low - count);
  const right = Math.max(start - 1, high - count);
  if (right < left) return;
  return first > last ? [right, left] : [left, right];
}

/** Rebase static targets independently of the formula owner's movement.
 * Quoted strings stay literal, even when INDIRECT uses them as addresses. */
export function deleteReferences(
  book: Workbook,
  sheetId: string,
  source: string,
  lines: LineDeletion,
) {
  const parsed = parseFormula(source);
  if (parsed.problem) throw Error("Unsupported formula blocks deletion");
  const { axis, start, count } = lines;
  let affected = false,
    broken = 0;
  for (const ref of parsed.references.slice().reverse()) {
    const area = resolve(book, sheetId, ref);
    if (!area) throw Error("Unresolved reference blocks deletion");
    if (area.sheetId !== lines.sheetId) continue;
    const first = ref.first[axis];
    const last = ref.last?.[axis] ?? first;
    // A column has an implicit full row span and survives row deletion.
    // Disclosure still includes it because its inputs can change.
    if (first === undefined || last === undefined) {
      affected = true;
      continue;
    }
    if (Math.max(first, last) < start) continue;
    if (Math.min(first, last) < start + count) affected = true;
    const span = survivingSpan(first, last, lines);
    if (!span) broken++;
    const next = span
      ? transformReference(parsed.source, ref, (p) => ({
          ...p,
          [axis]: span[p === ref.first ? 0 : 1],
        }))
      : "#REF!";
    source = source.slice(0, ref.start) + next + source.slice(ref.end);
  }
  if (source !== parsed.source && parseFormula(source).problem)
    throw Error("Unsupported transformed formula");
  return { source, affected, broken, dynamic: dynamicCalls(parsed) > 0 };
}
