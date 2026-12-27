import type { Cell } from "./index.js";
import type { ReferencePoint } from "./expression.js";
import type { Workbook } from "./workbook.js";
import { formulaTokens, referenceAt } from "./formula-tokens.js";

type Location = Readonly<{ book: Workbook; sheetId: string }>;

/** A bounded worksheet selection, or an identifier with no known destination.
 * The moving end of a selection is its extent. Neither endpoint is sorted.
 */
export type WorksheetDestination =
  | Readonly<{ kind: "range"; sheetId: string; anchor: Cell; extent: Cell }>
  | Readonly<{ kind: "unknown"; name: string }>;

function invalid(): never {
  throw RangeError("Use an address from A1 through XFD1048576.");
}

function point({ row, column }: ReferencePoint): Cell {
  if (row === undefined || column === undefined)
    throw RangeError(
      "Choose cells such as A1:B3 instead of entire rows or columns.",
    );
  return Object.freeze({ row, column });
}

// Use the same reference grammar as formula evaluation. Require a complete
// single reference, so an operator, a second area or a function is never run.
function reference(text: string) {
  try {
    const tokens = formulaTokens(text);
    if (tokens.length) {
      const ref = referenceAt(tokens, 0);
      if (ref.end === text.length) return ref;
    }
  } catch {
    // Replace parser diagnostics with a correction suitable for an input field.
  }
  return invalid();
}

/** Parse one local A1 cell. Dollar markers have no effect on a jump.
 * @throws RangeError on a qualifier, range, malformed or out-of-bounds address.
 * @example const cell = parseCellDestination("$c$3");
 */
export function parseCellDestination(input: string): Cell {
  const ref = reference(input.trim());
  if (ref.sheet !== undefined || ref.last) invalid();
  return point(ref.first);
}

/** Resolve a name box entry against immutable worksheet names and IDs.
 * Accepts A1 cells or rectangles, optionally qualified with a sheet name.
 * Quote spaces and double any apostrophe inside the quoted label. Identifiers
 * without a target return `unknown` without creating or changing any data.
 * @throws RangeError on malformed references, unknown sheets or whole axes.
 * @example
 * const place = resolveDestination(presenter.getSnapshot(), "'Q1 sales'!$C$8:A2");
 */
export function resolveDestination(
  { book, sheetId }: Location,
  input: string,
): WorksheetDestination {
  const text = input.trim();
  // Invalid cell-like input must never fall through to name creation.
  if (
    /^[A-Za-z_][A-Za-z0-9_.]{0,254}$/.test(text) &&
    !/^[A-Za-z]{1,3}\d+$/.test(text)
  )
    return Object.freeze({ kind: "unknown", name: text });
  const ref = reference(text);
  const name = ref.sheet?.toUpperCase();
  const matches = book.sheets.filter((s) =>
    name === undefined ? s.id === sheetId : s.name.toUpperCase() === name,
  );
  if (matches.length !== 1)
    throw RangeError("Choose an existing, unambiguous sheet name.");
  const anchor = point(ref.first);
  return Object.freeze({
    kind: "range",
    sheetId: matches[0].id,
    anchor,
    extent: ref.last ? point(ref.last) : anchor,
  });
}
