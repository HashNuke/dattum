import { freeze } from "./immutable.js";
import { restoreTables, type Tables } from "./tables.js";
import { checkConditions, type Conditions } from "./conditions.js";
import { patchLayout, type Layout } from "./layout.js";
import { patchFormats, type Formats } from "./styles.js";
import type { Cell } from "./index.js";
import { checkPosition, copyValue } from "@dattum/formulas/operations";
export { checkPosition, copyValue };

import type { Scalar, StoredValue, StoredCell } from "@dattum/formulas";
export type { Scalar, StoredValue, StoredCell };
// Clearing a cell is a separate operation. Table rows require a value,
// while scalar writes and proposal expectations also permit undefined.
export function isLiteral(value: unknown): value is string | number | boolean {
  return (
    typeof value === "string" ||
    typeof value === "boolean" ||
    Number.isFinite(value)
  );
}

type Row = Readonly<Record<number, StoredValue>>;
type Block = Readonly<Record<number, Row>>;
/** Worksheet visibility controls navigation only. Hidden worksheets can still
 * contain readable data and participate in calculations. The veryHidden
 * state also excludes a sheet from ordinary unhide controls. */
export type SheetVisibility = "visible" | "hidden" | "veryHidden";

/** Sparse immutable worksheet. Dimensions cover populated cells only. Use readStoredCell and storedCells to access values. */
export type Worksheet = Readonly<{
  id: string;
  name: string;
  /** Omission means visible. Snapshots must retain both hidden states. */
  visibility?: SheetVisibility | undefined;
  rows: number;
  columns: number;
  blocks: Readonly<Record<number, Block>>;
}>;
/** Revisioned document without session state. Sheet IDs are local to the workbook. */
export type Workbook = Readonly<{
  /** Increases on every committed edit, including worksheet visibility changes. */
  revision: number;
  /** Document revision of the latest edit other than worksheet visibility.
   * Defaults to revision and can be lower after a visibility-only edit.
   * Zero means unverified. It never makes a stored value trusted.
   * @example const lastEdit = book.contentRevision ?? book.revision;
   */
  contentRevision?: number | undefined;
  /** Counts in the original imported file, even after showing hidden sheets.
   * Keep these on save and restore. This disclosure does not grant permission
   * to change visibility. Omit for new workbooks and all-visible imports. */
  sourceHiddenSheets?:
    Readonly<{ hidden: number; veryHidden: number }> | undefined;
  sheets: readonly Worksheet[];
  dateSystem: 1900 | 1904;
  formats?: Formats;
  layout?: Layout;
  conditions?: Conditions;
  tables?: Tables;
}>;
// Stable IDs address editor state. Only formula text resolves a sheet by name.
export function sheetById(book: Workbook, id: string) {
  return book.sheets.find((sheet) => sheet.id === id);
}

// Keep presentation policy separate from the complete ID lookup used
// by calculations, storage, structural edits and low-level host reads.
export function isVisible({ visibility }: Worksheet) {
  return visibility === undefined || visibility === "visible";
}

export function visibleSheetById(book: Workbook, id: string) {
  const sheet = sheetById(book, id);
  return sheet && isVisible(sheet) ? sheet : undefined;
}

/** Return the worksheets available for navigation in workbook order.
 * Keep using the complete workbook for storage, calculations and references.
 * Visibility does not protect data from readers of the workbook.
 * @example
 * ```ts
 * const book = createWorkbook([
 *   { id: "rates", name: "Rates", visibility: "hidden" },
 *   { id: "orders", name: "Orders" }
 * ]);
 * const [first] = visibleSheets(book); // Orders
 * ```
 */
export function visibleSheets(book: Workbook): readonly Worksheet[] {
  return book.sheets.filter(isVisible);
}

/** Input for one worksheet. Omit cells for an empty sheet. */
export type SheetSource = Readonly<{
  id: string;
  name: string;
  /** Defaults to visible. At least one worksheet must be visible. */
  visibility?: SheetVisibility | undefined;
  cells?: Iterable<StoredCell>;
}>;

// Limit row-map copies during an edit, even for long, narrow worksheets.
export function blockIndex(row: number) {
  return Math.floor(row / 256);
}
/** Parse an uppercase, unqualified A1 address. Throws RangeError outside A1 through XFD1048576. */
export function parseAddress(text: string): Cell {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(text);
  if (!match) throw new RangeError("Invalid cell address");
  let n = 0;
  for (const c of match[1]) n = n * 26 + c.charCodeAt(0) - 64;
  const position = { row: Number(match[2]) - 1, column: n - 1 };
  checkPosition(position);
  return position;
}

/** Read one stored value without converting types. Returns undefined for a blank cell. */
export function readStoredCell(
  sheet: Worksheet,
  { row, column }: Cell,
): StoredValue | undefined {
  checkPosition({ row, column });
  return sheet.blocks[blockIndex(row)]?.[row]?.[column];
}

/** Iterate only populated coordinates in row-major order. */
export function* storedCells(sheet: Worksheet): Generator<StoredCell> {
  for (const block of Object.values(sheet.blocks)) {
    for (const r in block) {
      const row = Number(r);
      for (const c in block[row]) {
        const column = Number(c);
        yield { row, column, value: block[row][column] };
      }
    }
  }
}

/**
 * Construct a detached, immutable document at revision zero.
 * Optional display format ranges are validated and copied along with the sheet data.
 * Explicit visible and omitted visibility produce the same document shape.
 * @throws Error if identities, coordinates or stored values are invalid or duplicated,
 * a worksheet state is unknown, or the workbook has no visible worksheet.
 * @example
 * ```ts
 * const book = createWorkbook([{ id: "s1", name: "Stock", cells: [
 *   { row: 0, column: 0, value: 0 }
 * ] }]);
 * ```
 */
export function createWorkbook(
  sources: readonly SheetSource[],
  dateSystem: 1900 | 1904 = 1900,
  formats?: Formats,
): Workbook {
  if (!sources.length || !(dateSystem === 1900 || dateSystem === 1904))
    throw Error("Invalid workbook");
  const ids = new Set<string>(),
    names = new Set<string>();
  const sheets = Array.from(
    sources,
    ({ id, name, visibility = "visible", cells = [] }) => {
      const key = name.toUpperCase();
      if (
        !id.trim() ||
        !name.trim() ||
        name.length > 31 ||
        /[\\/?*:[\]]|^'|'$/.test(name) ||
        names.has(key) ||
        ids.has(id)
      )
        throw Error("Invalid or duplicate sheet");
      ids.add(id);
      names.add(key);
      return writeSheet(
        {
          id,
          name,
          ...(visibility === "visible" ? {} : { visibility }),
          rows: 0,
          columns: 0,
          blocks: {},
        },
        cells,
        true,
      );
    },
  );
  const base: Workbook = {
    revision: 0,
    dateSystem,
    sheets: freeze(sheets),
  };
  if (formats === undefined) return sealWorkbook(base);
  const checked = patchFormats(base, formats);
  return sealWorkbook(checked.length ? { ...base, formats: checked } : base);
}

// Revisions and bounded counts arrive from both callers and cloned snapshots.
export function validCount(value: number, limit = Number.MAX_SAFE_INTEGER) {
  return Number.isSafeInteger(value) && value >= 0 && value <= limit;
}

// Structured cloning strips freezes. Only share a document built in this realm.
const owned = new WeakSet<Workbook>();
export function sealWorkbook(book: Workbook) {
  if (!validCount(book.revision)) throw Error("Invalid revision");
  // Enforce the roster invariant at the shared boundary for creation,
  // restoration, edits and history. Core always omits the visible default.
  let visible = false;
  for (const { visibility } of book.sheets) {
    if (visibility === undefined) visible = true;
    else if (visibility !== "hidden" && visibility !== "veryHidden")
      throw Error("Invalid worksheet visibility");
  }
  if (!visible) throw Error("A workbook requires a visible worksheet");
  owned.add(book);
  return freeze(book);
}

/**
 * Validate a workbook after structured cloning and return an immutable
 * snapshot. Uses the same restoration rules as createWorkbookEditor.
 * Already owned snapshots can be shared by identity. No editor, history
 * or change subscriptions are created. Restoring a clone recomputes
 * dimensions from its stored cells and throws if editor validation fails.
 *
 * The snapshot includes all worksheets and saved formula results.
 * Restoration grants no file permissions and does not evaluate formulas.
 * @example
 * ```ts
 * const copy = restoreWorkbook(structuredClone(editor.getWorkbook()));
 * const tabs = visibleSheets(copy);
 * ```
 */
export function ownWorkbook(book: Workbook): Workbook {
  if (owned.has(book)) return book;
  const { revision, contentRevision = revision, sourceHiddenSheets } = book;
  if (!validCount(contentRevision, revision)) throw Error("Invalid revision");
  const copy = createWorkbook(
    book.sheets.map((s) => ({
      id: s.id,
      name: s.name,
      visibility: s.visibility,
      cells: storedCells(s),
    })),
    book.dateSystem,
  );
  let original;
  if (sourceHiddenSheets !== undefined) {
    const { hidden, veryHidden } = sourceHiddenSheets;
    const total = hidden + veryHidden;
    if (
      !validCount(hidden) ||
      !validCount(veryHidden) ||
      !total ||
      total >= copy.sheets.length
    )
      throw Error("Invalid hidden worksheet counts");
    original = freeze({ hidden, veryHidden });
  }
  const layout =
    book.layout === undefined
      ? undefined
      : patchLayout(copy, book.layout, true);
  return sealWorkbook({
    ...copy,
    ...(book.tables !== undefined && {
      tables: restoreTables({ ...copy, layout, revision }, book.tables),
    }),
    revision,
    ...(contentRevision !== revision && { contentRevision }),
    ...(original && { sourceHiddenSheets: original }),
    ...(book.conditions !== undefined && {
      conditions: checkConditions(copy, book.conditions),
    }),
    ...(layout !== undefined && { layout }),
    ...(book.formats !== undefined && {
      formats: patchFormats(copy, book.formats),
    }),
  });
}

function mutable<T>(record?: Record<number, T>): Record<number, T> {
  if (!record) return {};
  return Object.isFrozen(record) ? { ...record } : record;
}
type Line = Record<number, StoredValue>;
type Group = Record<number, Line>;
// Initial imports validate every cell. Revisions share untouched frozen
// blocks and copy each affected row once, even on a large paste.
export function writeSheet(
  sheet: Worksheet,
  writes: Iterable<Cell & { value: StoredValue | undefined }>,
  initial = false,
): Worksheet {
  const blocks: Record<number, Group> = { ...sheet.blocks };
  let { rows, columns } = sheet;
  let shrink = false;
  for (const { row, column, value } of writes) {
    if (initial) checkPosition({ row, column });
    const key = blockIndex(row);
    const group = (blocks[key] = mutable(blocks[key]));
    const line = (group[row] = mutable(group[row]));
    if (initial && Object.hasOwn(line, column)) throw Error("Duplicate cell");
    // Only validated transactions can use undefined to clear a cell.
    const stored = initial ? copyValue(value!) : value;
    if (stored === undefined) {
      delete line[column];
      shrink ||= columns === column + 1 || rows === row + 1;
    } else {
      line[column] = stored;
      rows = Math.max(rows, row + 1);
      columns = Math.max(columns, column + 1);
    }
  }
  if (shrink) {
    rows = 0;
    columns = 0;
  }
  for (const index in blocks) {
    const group = blocks[index];
    if (!initial && !shrink && Object.isFrozen(group)) continue;
    for (const key in group) {
      const line = group[key];
      // Clean a cleared row once, even when undoing thousands of adjacent writes.
      if (!initial && !Object.isFrozen(line) && !Object.keys(line).length) {
        delete group[key];
        continue;
      }
      if (shrink) {
        rows = Math.max(rows, Number(key) + 1);
        columns = Math.max(columns, Number(Object.keys(line).at(-1)) + 1);
      }
      freeze(line);
    }
    if (!initial && !Object.isFrozen(group) && !Object.keys(group).length)
      delete blocks[index];
    freeze(group);
  }
  return freeze({
    ...sheet,
    rows,
    columns,
    blocks: freeze(blocks),
  });
}
