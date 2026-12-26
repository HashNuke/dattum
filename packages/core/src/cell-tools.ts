import { entryPermission } from "./authored.js";
import { commitWorksheet, entrySession } from "./formula-session.js";
import { intersects, mergeAt } from "./layout.js";
import type { MenuCommand, MenuContext, MenuGroup } from "./menus.js";
import type { CellWrite } from "./transactions.js";
import { blockIndex } from "./workbook.js";

type State = MenuContext["snapshot"];

function target(state: State) {
  const { book, sheetId, range, formatRange } = state;
  // The presenter snaps both endpoints to their owners. Each endpoint
  // therefore includes the full merged cell even on reversed selections.
  // An interior merge must never expand that rectangle into its neighbours.
  if (range !== formatRange) {
    let bottom = range.row + range.rows,
      right = range.column + range.columns;
    for (const at of [state.selection, state.extent]) {
      const merge = mergeAt(book, { ...at, sheetId });
      if (!merge) continue;
      bottom = Math.max(bottom, merge.row + merge.rows);
      right = Math.max(right, merge.column + merge.columns);
    }
    if (
      formatRange.row !== range.row ||
      formatRange.column !== range.column ||
      formatRange.rows !== bottom - range.row ||
      formatRange.columns !== right - range.column
    )
      throw Error("Select the entire merged area first.");
  }
  if (
    book.tables?.some(
      (t) => t.sheetId === sheetId && intersects(t, formatRange),
    )
  )
    throw Error("Select cells outside the table.");
  return formatRange;
}

function clearContents({
  presenter,
  snapshot,
}: Parameters<MenuCommand["run"]>[0]) {
  const session = entrySession(presenter, snapshot);
  const { book, sheetId, revision } = snapshot;
  const { row, column, rows, columns } = target(snapshot);
  const sheet = book.sheets.find((s) => s.id === sheetId)!;
  const { entry } = session;
  const grant = entryPermission(entry.editor, entry);
  const writes: CellWrite[] = [];
  let apply = grant.writeLiteral;
  // Skip absent blocks and visit only populated columns of selected rows.
  // Even a full worksheet selection has at most 4,096 block lookups.
  const end = blockIndex(Math.min(row + rows, sheet.rows) - 1);
  for (let i = blockIndex(row); i <= end; i++) {
    const block = sheet.blocks[i];
    if (!block) continue;
    for (const r in block) {
      const y = Number(r);
      if (y < row || y >= row + rows) continue;
      for (const c in block[y]) {
        const x = Number(c);
        if (x < column || x >= column + columns) continue;
        if (writes.length === 100000)
          throw Error("Clear at most 100,000 populated cells at once.");
        if (typeof block[y][x] === "object" && grant.formulas)
          apply = grant.formulas.replace;
        writes.push({ sheetId, row: y, column: x, value: undefined });
      }
    }
  }
  if (writes.length)
    commitWorksheet(presenter, session, snapshot, () =>
      apply(revision, writes),
    );
}

/**
 * Compose selection commands on an authored worksheet. Clear contents removes
 * up to 100,000 stored values in one history entry, retaining formats and layout.
 * Clearing formulas requires formula entry. A protected value, a table or a
 * partial interior merge rejects the entire action. A merged endpoint counts
 * in full, so a drag from C2 to a merged B1:C1 clears the displayed B1:C2
 * rectangle, including B2. An empty clear preserves redo.
 * @example
 * ```ts
 * const tools = cellTools();
 * const menus = { bar: [tools.group], context: tools.group.items, commands: tools.commands };
 * ```
 */
export function cellTools(): {
  group: MenuGroup;
  commands: readonly MenuCommand[];
} {
  const enabled = ({ snapshot }: MenuContext) => snapshot.canEditCells;
  const commands: MenuCommand[] = [
    {
      id: "clearContents",
      label: "Clear contents",
      enabled,
      run: clearContents,
    },
  ];
  return {
    group: { label: "Cells", items: commands.map((c) => c.id) },
    commands,
  };
}
