import { allVisible } from "./visibility.js";
import {
  address,
  readStoredCell,
  storedCells,
  type StoredValue,
  type Workbook,
  type Worksheet,
} from "@dattum/core";
import { InputIssue } from "./input-issue.js";
import { expandedTextLimit } from "./limit.js";
import type { XlsxTextIssue } from "./preserve.js";
import { invalidUnicode } from "./text.js";

export type LiteralEdit = number | boolean | string;

function textProblem(value: StoredValue): XlsxTextIssue["kind"] | undefined {
  if (typeof value !== "string") return "type";
  if (!value.length) return "empty";
  if (value.length > 32767) return "length";
  if (invalidUnicode.test(value)) return "character";
  // LF is the only supported control. In particular, trim() leaves NEL
  // (U+0085) intact even at the edge of a cell.
  for (const ch of value) {
    const code = ch.charCodeAt(0);
    if ((code < 32 && ch !== "\n") || (code >= 127 && code <= 159))
      return "character";
  }
  if (value.trim() !== value) return "edgeSpace";
}

/** Edits keyed by stable sheet ID and source cell address. An empty map
 * means the original still represents the committed document. */
export type ValueChanges = Map<string, Map<string, LiteralEdit>>;

// A new field in core requires an explicit preservation decision. The runtime
// check also covers workbooks from JavaScript and other package versions.
// A distinct content revision records a visibility change. The narrow
// literal-only writer cannot claim to preserve that edit, even after undo.
const workbookFields = {
  revision: true,
  sheets: true,
  dateSystem: true,
  formats: true,
  layout: true,
  conditions: true,
  tables: true,
} satisfies Record<
  Exclude<keyof Workbook, "contentRevision" | "sourceHiddenSheets">,
  true
>;
const sheetFields = {
  id: true,
  name: true,
  visibility: true,
  rows: true,
  columns: true,
  blocks: true,
} satisfies Record<keyof Worksheet, true>;

function onlyFields(value: object, fields: object) {
  return Object.keys(value).every((key) => Object.hasOwn(fields, key));
}

// The first input is always the fresh, bounded decoder output. Traverse it,
// never an arbitrary object supplied by a host. Format runs have a fixed
// maximum depth and property order has no meaning.
function same(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
  if (
    Array.isArray(a)
      ? !Array.isArray(b) || a.length !== b.length
      : Array.isArray(b)
  )
    return false;
  const keys = Object.keys(a);
  return (
    keys.length === Object.keys(b).length &&
    keys.every(
      (key) =>
        Object.hasOwn(b, key) && same(Reflect.get(a, key), Reflect.get(b, key)),
    )
  );
}

function equalValue(a: StoredValue, b: StoredValue) {
  if (a && typeof a === "object" && "formula" in a) {
    // Committed edits invalidate saved values. Only the original formula
    // source may survive into a preserved file. Never copy a host cache.
    return (
      b &&
      typeof b === "object" &&
      "formula" in b &&
      b.formula === a.formula &&
      onlyFields(b, { formula: true, cached: true })
    );
  }
  return same(a, b);
}

// Undo can restore an empty layer instead of deleting its field. These
// encodings represent the same workbook and neither needs an XML part.
function populated<T extends readonly unknown[]>(list: T | undefined) {
  return Array.isArray(list) && list.length === 0 && !Object.keys(list).length
    ? undefined
    : list;
}

/** Compare committed state with the original file's decoded workbook.
 * Reject the entire request on any unrepresentable change. Pair sparse
 * iterators so neither a distant last row nor a blank column costs a scan. */
export function preservedChanges(
  original: Workbook,
  current: Workbook,
  onTextIssue?: (issue: XlsxTextIssue) => void,
): ValueChanges | undefined {
  if (
    !current ||
    !onlyFields(current, workbookFields) ||
    !Number.isSafeInteger(current.revision) ||
    current.revision < 0 ||
    !Array.isArray(current.sheets) ||
    current.sheets.length !== original.sheets.length ||
    !allVisible(original) ||
    !allVisible(current) ||
    current.dateSystem !== original.dateSystem ||
    !same(populated(original.formats), populated(current.formats)) ||
    populated(original.tables) !== undefined ||
    populated(current.tables) !== undefined ||
    populated(original.layout) !== undefined ||
    populated(current.layout) !== undefined ||
    populated(original.conditions) !== undefined ||
    populated(current.conditions) !== undefined
  )
    return;

  const edits: ValueChanges = new Map();
  let units = 0;
  for (const [i, source] of original.sheets.entries()) {
    const target: Worksheet = current.sheets[i];
    if (
      !target ||
      !onlyFields(target, sheetFields) ||
      source.id !== target.id ||
      source.name !== target.name ||
      !target.blocks
    )
      return;
    const changes = new Map<string, LiteralEdit>();
    const cells = storedCells(target);
    for (const sourceCell of storedCells(source)) {
      const match = cells.next();
      if (
        match.done ||
        match.value.row !== sourceCell.row ||
        match.value.column !== sourceCell.column
      ) {
        // A missing coordinate can mean deletion or an earlier insertion.
        // Confirm deletion by point lookup before sending the user to a cell.
        if (
          typeof sourceCell.value === "string" &&
          readStoredCell(target, sourceCell) === undefined
        )
          onTextIssue?.({
            kind: "empty",
            sheetIndex: i,
            row: sourceCell.row,
            column: sourceCell.column,
          });
        return;
      }
      const cell = match.value;
      // A host can supply a structurally typed document. Require the same
      // address from point lookup as from iteration, including sparse rows.
      if (readStoredCell(target, sourceCell) !== cell.value) return;
      const a = sourceCell.value,
        b = cell.value;
      if (typeof b === "string") {
        units += b.length;
        if (units > expandedTextLimit)
          throw new InputIssue(
            "limit",
            "Expanded cell text exceeds workbook limit",
          );
      }
      if (equalValue(a, b)) continue;
      if (typeof a === "string") {
        const kind = textProblem(b);
        if (kind) {
          onTextIssue?.({
            kind,
            sheetIndex: i,
            row: cell.row,
            column: cell.column,
          });
          return;
        }
      }
      if (
        typeof b !== typeof a ||
        !(
          (typeof b === "string" && a !== "") ||
          typeof b === "boolean" ||
          (typeof b === "number" && Number.isFinite(b))
        )
      )
        return;
      changes.set(address(cell), b);
    }
    // Clearing the last text cell can shrink the used area. Check dimensions
    // after the paired walk so the refusal can still name that cell.
    if (
      !cells.next().done ||
      source.rows !== target.rows ||
      source.columns !== target.columns
    )
      return;
    if (changes.size) edits.set(source.id, changes);
  }
  return edits;
}
