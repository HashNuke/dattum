import {
  createFormulaEngine,
  type Calculation,
  type FormulaCell,
  type FormulaRange,
  type FormulaSheet,
  type FormulaSnapshot,
  type FormulaSource,
} from "@dattum/formulas";
import type { WorkbookEditor } from "./transactions.js";
import {
  blockIndex,
  storedCells,
  readStoredCell,
  type Workbook,
  type Worksheet,
} from "./workbook.js";

export type { Calculation };

// Read narrow rectangles directly. For broad/open ranges walk only populated
// rows and columns, skipping entire sparse blocks outside the requested span.
function* populated(
  sheet: Worksheet,
  { top, left, right, bottom }: FormulaRange,
) {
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

function adapt(sheet: Worksheet): FormulaSheet {
  return {
    id: sheet.id,
    name: sheet.name,
    read: (at) => readStoredCell(sheet, at),
    cells: () => storedCells(sheet),
    range: (bounds) => populated(sheet, bounds),
  };
}

/**
 * Calculate from the committed workbook through the standalone formula engine.
 * Computed scalars stay outside stored source and imported caches. Release the
 * observer with dispose() when the document closes.
 * @example
 * const calculation = createCalculation(editor);
 * const total = calculation.read({sheetId:"sales",row:0,column:3});
 * calculation.dispose();
 */
export function createCalculation(editor: WorkbookEditor): Calculation {
  return createFormulaEngine(calculationSource(editor));
}

// Keep sparse range reads and dependency policy identical for an editor
// and a one-time calculation on a validated, immutable workbook.
export function formulaSnapshot(workbook: Workbook): FormulaSnapshot {
  return {
    revision: workbook.revision,
    sheets: workbook.sheets.map(adapt),
    externalDependencies: !!workbook.conditions?.length,
  };
}

/** Project the editor's sparse blocks and ordered notifications into a read-only formula source. */
export function calculationSource(editor: WorkbookEditor): FormulaSource {
  let previous: Workbook | undefined;
  let snapshot: FormulaSnapshot;
  return {
    getSnapshot() {
      const workbook = editor.getWorkbook();
      // Dependency cursors are bound to the exact snapshot identity. Avoid
      // allocating a fresh sheet roster for every grid read or subscription.
      if (workbook !== previous) {
        snapshot = formulaSnapshot(workbook);
        previous = workbook;
      }
      return snapshot;
    },
    // Keep watches in editor subscription order. Earlier listeners can
    // submit another edit or cancel a watch before delivery.
    subscribeAfterCommit: (listener) => editor.subscribe(listener),
    subscribe(notify) {
      return editor.subscribeChanges(({ revision, changes }) => {
        const cells: FormulaCell[] = [];
        for (const change of changes) {
          if (!("sheetId" in change) || change.sheetId === undefined) {
            notify({ revision });
            return;
          }
          cells.push({
            row: change.row,
            column: change.column,
            sheetId: change.sheetId,
          });
        }
        notify({ revision, changes: cells });
      });
    },
  };
}
