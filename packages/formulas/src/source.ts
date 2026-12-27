import type { FormulaCell } from "./references.js";
import type { FormulaSheet } from "./sheet.js";

/** Immutable sheet roster at one nonnegative, safe integer revision.
 * A host must publish a new object for each revision and never reuse a revision
 * for a different object, even across undo or redo.
 */
export type FormulaSnapshot = Readonly<{
  revision: number;
  sheets: readonly FormulaSheet[];
  /** True when other consumers, such as a formatting rule, can also reference cells. */
  externalDependencies?: boolean;
}>;

/** A committed revision. Missing changes force a full scan. An empty array
 * promises that no cells on the retained sheets changed. Supply every affected
 * coordinate, including removals and new or rewritten formulas, or omit the list.
 */
export type FormulaChange = Readonly<{
  revision: number;
  changes?: readonly FormulaCell[];
}>;

/**
 * Trusted synchronous source. The engine can read the entire document.
 * DependencyAccess only restricts inspection. Supply snapshots from this source
 * to one document's engine for its lifetime, then dispose it.
 */
export interface FormulaSource {
  /** Return the same immutable object until the next committed revision. */
  getSnapshot(): FormulaSnapshot;
  /** Notify after publishing the snapshot. Return the unsubscribe function.
   * Do not call the listener during registration or while the engine is reading.
   */
  subscribe(listener: (change: FormulaChange) => void): () => void;
  /** Optional notification phase for hosts that coalesce nested edits. Called
   * once per dependency watch. Notify after the main change feed and return
   * an unsubscribe function. By default all watches share the change feed.
   */
  subscribeAfterCommit?(listener: () => void): () => void;
}

/** Validate the identity requirements used by name resolution and dependency keys. */
export function sheetIndex({ revision, sheets }: FormulaSnapshot) {
  if (!Number.isSafeInteger(revision) || revision < 0)
    throw new RangeError("Invalid snapshot revision");
  if (!sheets.length) throw new Error("Missing worksheet");
  const index = new Map<string, FormulaSheet>();
  const names = new Set<string>();
  for (const sheet of sheets) {
    const name = sheet.name.toUpperCase();
    if (
      !sheet.id.trim() ||
      !name.trim() ||
      index.has(sheet.id) ||
      names.has(name)
    )
      throw new Error("Invalid or duplicate worksheet");
    index.set(sheet.id, sheet);
    names.add(name);
  }
  return index;
}

// A blank final worksheet can be appended and removed without scanning the
// rest of a large workbook. Inspect it instead of accepting an unchecked hint.
export function rosterChange(before: FormulaSnapshot, after: FormulaSnapshot) {
  const a = before.sheets,
    b = after.sheets;
  if (Math.abs(a.length - b.length) > 1) return "rebuild";
  for (let i = 0; i < Math.min(a.length, b.length); i++)
    if (a[i].id !== b[i].id || a[i].name !== b[i].name) return "rebuild";
  if (a.length === b.length) return "same";
  const longer = a.length > b.length ? a : b;
  for (const _cell of longer[longer.length - 1].cells()) return "rebuild";
  return "blank";
}
