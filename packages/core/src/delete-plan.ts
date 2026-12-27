import { checkDeletionCaches } from "./delete-caches.js";
import { deleteReferences, type LineDeletion } from "./delete-references.js";
import { deleteGeometry, type DeletionGeometry } from "./delete-geometry.js";
import type { FormulaCell } from "@dattum/formulas";
import {
  permit,
  structuralWrite,
  type FormulaDiff,
  type ReferencePolicy,
  type Write,
} from "./structural.js";
import { storedCells, type Workbook } from "./workbook.js";
import type { WorksheetWindow } from "./worksheet.js";

/** A formula lost with its row or column, or the exact change to a surviving owner. */
export type DeletionExample =
  | Readonly<{ kind: "removed"; from: FormulaCell; before: string }>
  | Readonly<{ kind: "changed" } & FormulaDiff>;

/** Effects on stored cells and geometry, independent of calculated values.
 * Movement and rewriting can affect the same formula. Counts can overlap. */
export type DeletionImpact = Readonly<{
  /** Populated cells in the removed lines, including formula owners. */
  removed: number;
  /** Subset of removed cells outside the displayed selection. */
  outside: number;
  /** Populated cells that shift into earlier coordinates. */
  moved: number;
  removedFormulas: number;
  movedFormulas: number;
  rewrittenFormulas: number;
  /** Surviving owners with at least one newly lost reference. */
  brokenFormulas: number;
  /** Individual reference occurrences replaced by #REF!. */
  brokenReferences: number;
  /** Surviving formulas that read the cut through an unchanged static reference. */
  unchangedFormulas: number;
  /** Surviving owners with INDIRECT. Literal addresses stay unchanged. */
  dynamicFormulas: number;
  /** First 20 formula changes in storage order, with permission to read the owner. */
  examples: readonly DeletionExample[];
  geometry: DeletionGeometry;
}>;

/** Prepare a fresh plan at both review and commit. Retain only the summary
 * during confirmation. Policy checks never receive values in coordinates. */
export function planDeletion(
  book: Workbook,
  lines: LineDeletion,
  selection: WorksheetWindow,
  formulas: boolean,
  policy?: ReferencePolicy,
) {
  const { axis, start, count, sheetId } = lines;
  if (book.tables?.some((t) => t.sheetId === sheetId))
    throw Error("Cannot delete lines on a table sheet.");
  if (book.conditions?.some((c) => c.sheetId === sheetId))
    throw Error("Remove conditional rules before deletion.");
  const { formats, layout, summary } = deleteGeometry(book, lines, !!policy);
  const changes = new Map<string, Write>();
  let cached = false;
  const examples: DeletionExample[] = [];
  let removed = 0,
    outside = 0,
    moved = 0,
    removedFormulas = 0,
    movedFormulas = 0,
    rewrittenFormulas = 0,
    brokenFormulas = 0,
    brokenReferences = 0,
    dynamicFormulas = 0,
    unchangedFormulas = 0;
  for (const sheet of book.sheets) {
    for (const { row, column, value } of storedCells(sheet)) {
      const from = { sheetId: sheet.id, row, column };
      const shifts = sheet.id === sheetId && from[axis] >= start;
      const lost = shifts && from[axis] < start + count;
      const moving = shifts && !lost;
      const to = moving ? { ...from, [axis]: from[axis] - count } : from;
      if (shifts) {
        permit(policy, from, "read");
        permit(policy, from, "write");
        structuralWrite(changes, from);
        if (lost) {
          removed++;
          if (
            row < selection.row ||
            column < selection.column ||
            row >= selection.row + selection.rows ||
            column >= selection.column + selection.columns
          )
            outside++;
        } else {
          permit(policy, to, "write");
          moved++;
        }
      }
      let replacement = value;
      if (typeof value === "object" && "formula" in value) {
        if (value.cached !== undefined) cached = true;
        const before = value.formula;
        let result;
        try {
          result = deleteReferences(book, sheet.id, before, lines);
        } catch (error) {
          // A parser failure in an inaccessible owner must not disclose
          // even the failure category to the reviewer.
          if (!shifts) permit(policy, from, "read");
          throw error;
        }
        const after = result.source;
        const rewritten = !lost && after !== before;
        if (!shifts && !rewritten && !result.affected && !result.dynamic)
          continue;
        if (!shifts) {
          permit(policy, from, "read");
          if (rewritten) permit(policy, from, "write");
        }
        if (value.cached !== undefined)
          throw Error("Cannot delete, move or change a cached formula.");
        if ((shifts || rewritten) && !formulas)
          throw Error(
            "Enable formula editing before deleting, moving or changing formulas.",
          );
        if (lost) {
          removedFormulas++;
          if (examples.length < 20)
            examples.push(
              Object.freeze({
                kind: "removed",
                from: Object.freeze(from),
                before,
              }),
            );
        } else {
          if (result.dynamic) dynamicFormulas++;
          if (moving) movedFormulas++;
          if (rewritten) {
            rewrittenFormulas++;
            replacement = Object.freeze({ formula: after });
          } else if (result.affected) unchangedFormulas++;
          if (result.broken) {
            brokenFormulas++;
            brokenReferences += result.broken;
          }
          if ((moving || rewritten) && examples.length < 20)
            examples.push(
              Object.freeze({
                kind: "changed",
                from: Object.freeze(from),
                to: Object.freeze(to),
                before,
                after,
              }),
            );
        }
      }
      if (moving || (!lost && replacement !== value))
        structuralWrite(changes, to, replacement);
    }
  }
  if (cached && (changes.size || formats || layout))
    checkDeletionCaches(book, lines, policy);
  const impact: DeletionImpact = Object.freeze({
    removed,
    outside,
    moved,
    removedFormulas,
    movedFormulas,
    rewrittenFormulas,
    brokenFormulas,
    brokenReferences,
    unchangedFormulas,
    dynamicFormulas,
    examples: Object.freeze(examples),
    geometry: summary,
  });
  return { writes: [...changes.values()], formats, layout, impact };
}
