import {
  blockIndex,
  ownWorkbook,
  sealWorkbook,
  readStoredCell,
  type StoredValue,
  type Workbook,
  type Worksheet,
} from "./workbook.js";
import type { Cell } from "./index.js";

/** One typed replacement. Pass undefined explicitly to clear a populated cell. */
export type CellWrite = Cell &
  Readonly<{ sheetId: string; value: string | boolean | number | undefined }>;

/** A local workbook session. Selection and draft text belong to the presenter. */
export interface WorkbookEditor {
  /** Return the current immutable revision. */
  getWorkbook(): Workbook;
  /** Commit a batch atomically. Returns the resulting revision, unchanged for a no-op.
   * @throws Error on stale revision, duplicate targets, invalid coordinates or type errors.
   */
  apply(baseRevision: number, writes: readonly CellWrite[]): number;
  /** Restore the previous document as a new revision. False when history is empty. */
  undo(): boolean;
  /** Whether an undo is available. */
  canUndo(): boolean;
  /** Listen for successful changes. Call the returned function to unsubscribe. */
  subscribe(listener: () => void): () => void;
}

/**
 * Interpret a draft according to the original type. New values default to literal text.
 * @throws Error for invalid decimal/Boolean input or read-only formula and error cells.
 */
export function parseCellEdit(
  previous: StoredValue | undefined,
  text: string,
): CellWrite["value"] {
  if (typeof previous === "object")
    throw Error("Formula and error cells are read-only");
  if (!text) return undefined;
  if (typeof previous === "number") {
    if (
      !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text) ||
      !Number.isFinite(Number(text))
    )
      throw Error("Enter a finite decimal number");
    return Number(text) || 0;
  }
  if (typeof previous === "boolean") {
    if (!/^(true|false)$/i.test(text)) throw Error("Enter TRUE or FALSE");
    return text.toLowerCase() === "true";
  }
  return text;
}

type Line = Record<number, StoredValue>;
type Group = Record<number, Line>;
function replace(sheet: Worksheet, writes: CellWrite[]): Worksheet {
  const blocks: Record<number, Group> = { ...sheet.blocks };
  let { rows, columns } = sheet;
  let shrink = false;
  // Clone each touched block and row only once. Unchanged frozen records remain shared.
  for (const { row, column, value } of writes) {
    const key = blockIndex(row);
    if (!blocks[key] || Object.isFrozen(blocks[key]))
      blocks[key] = { ...blocks[key] };
    const group = blocks[key];
    if (!group[row] || Object.isFrozen(group[row]))
      group[row] = { ...group[row] };
    if (value === undefined) {
      delete group[row][column];
      if (!Object.keys(group[row]).length) delete group[row];
      if (!Object.keys(group).length) delete blocks[key];
      shrink ||= columns === column + 1 || rows === row + 1;
    } else {
      group[row][column] = value;
      rows = Math.max(rows, row + 1);
      columns = Math.max(columns, column + 1);
    }
  }
  if (shrink) {
    rows = 0;
    columns = 0;
  }
  for (const group of Object.values(blocks)) {
    if (!shrink && Object.isFrozen(group)) continue;
    for (const key in group) {
      const line = group[key];
      if (shrink) {
        rows = Math.max(rows, Number(key) + 1);
        columns = Math.max(columns, Number(Object.keys(line).at(-1)) + 1);
      }
      Object.freeze(line);
    }
    Object.freeze(group);
  }
  return Object.freeze({
    ...sheet,
    rows,
    columns,
    blocks: Object.freeze(blocks),
  });
}

export function workbookEditor(initial: Workbook): WorkbookEditor {
  let current = ownWorkbook(initial);
  const history: Workbook[] = [];
  const listeners = new Set<() => void>();
  function publish(sheets: Workbook["sheets"]) {
    const revision = current.revision + 1;
    current = sealWorkbook({ ...current, revision, sheets });
    for (const notify of [...listeners]) notify();
    return revision;
  }
  return {
    getWorkbook: () => current,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    canUndo: () => history.length > 0,
    undo() {
      if (history.length && current.revision === Number.MAX_SAFE_INTEGER)
        throw new RangeError("Revision exhausted");
      const previous = history.pop();
      if (!previous) return false;
      publish(previous.sheets);
      return true;
    },
    apply(baseRevision, writes) {
      if (baseRevision !== current.revision)
        throw Error("Stale workbook revision");
      const grouped = new Map<Worksheet, CellWrite[]>();
      const seen = new Set<string>();
      for (const write of writes) {
        const { sheetId, row, column, value } = write;
        const sheet = current.sheets.find((s) => s.id === sheetId);
        if (!sheet) throw Error("Unknown sheet");
        const previous = readStoredCell(sheet, { row, column });
        const id = JSON.stringify([sheetId, row, column]);
        if (seen.has(id)) throw Error("Duplicate write");
        seen.add(id);
        if (typeof previous === "object") throw Error("Read-only cell");
        if (
          !Object.hasOwn(write, "value") ||
          (value !== undefined &&
            (!["string", "number", "boolean"].includes(typeof value) ||
              (typeof value === "number" && !Number.isFinite(value)) ||
              (previous !== undefined && typeof previous !== typeof value)))
        )
          throw Error("Invalid cell type");
        if (value === previous) continue;
        if (!grouped.has(sheet)) grouped.set(sheet, []);
        grouped
          .get(sheet)!
          .push({ sheetId, row, column, value: value === 0 ? 0 : value });
      }
      if (!grouped.size) return current.revision;
      const sheets = current.sheets.map((sheet) => {
        const batch = grouped.get(sheet);
        return batch ? replace(sheet, batch) : sheet;
      });
      if (current.revision === Number.MAX_SAFE_INTEGER)
        throw new RangeError("Revision exhausted");
      history.push(current);
      return publish(Object.freeze(sheets));
    },
  };
}
