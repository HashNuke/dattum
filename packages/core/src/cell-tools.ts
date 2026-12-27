import { entryPermission } from "./authored.js";
import { commitWorksheet, entrySession } from "./formula-session.js";
import { intersects, mergeAt, type LayoutEdit } from "./layout.js";
import type { MenuCommand, MenuContext, MenuGroup } from "./menus.js";
import type { CellWrite } from "./transactions.js";
import { blockIndex } from "./workbook.js";

type State = MenuContext["snapshot"];

export function visualTarget(state: State) {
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
  return formatRange;
}

export function cellTarget(state: State) {
  const formatRange = visualTarget(state);
  const { book, sheetId } = state;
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
  const { row, column, rows, columns } = cellTarget(snapshot);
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

function layout(
  { presenter, snapshot }: Parameters<MenuCommand["run"]>[0],
  merge: boolean,
) {
  const session = entrySession(presenter, snapshot);
  const { book, sheetId, wholeRows, wholeColumns, revision } = snapshot;
  if (merge && (wholeRows || wholeColumns))
    throw Error("Select a rectangle instead of whole rows or columns.");
  const area = cellTarget(snapshot);
  const edits: LayoutEdit[] = [];
  if (merge) {
    if (area.rows * area.columns < 2)
      throw Error("Select at least two cells to merge.");
    if (area.rows > 256 || area.columns > 256)
      throw Error("Merge at most 256 rows and 256 columns.");
    // applyLayout checks for overlaps and a value in any non-owner cell.
    // The presenter resolves both selection endpoints to the new owner.
    edits.push({ kind: "merge", sheetId, ...area });
  } else {
    for (const item of book.layout ?? []) {
      if (
        item.kind === "merge" &&
        item.sheetId === sheetId &&
        intersects(item, area)
      )
        edits.push({
          kind: "unmerge",
          sheetId,
          row: item.row,
          column: item.column,
        });
    }
    if (!edits.length) throw Error("No merged cells in the selection.");
  }
  commitWorksheet(presenter, session, snapshot, () =>
    session.entry.editor.applyLayout(revision, edits),
  );
}

/**
 * Compose selection commands on an authored worksheet. Clear contents removes
 * up to 100,000 stored values in one history entry, retaining formats and layout.
 * Clearing formulas requires formula entry. A protected value, a table or a
 * partial interior merge rejects the entire action. A merged endpoint counts
 * in full, so a drag from C2 to a merged B1:C1 clears the displayed B1:C2
 * rectangle, including B2. An empty clear preserves redo.
 *
 * Merge cells combines a rectangle up to 256 rows by 256 columns. By default
 * only the top-left cell may contain data. Pass a {@link reviewedMerge} action
 * to confirm loss instead. Unmerge cells separates every fully selected
 * merge in one transaction. Both preserve stored styles and column widths.
 * @example
 * ```ts
 * const tools = cellTools();
 * const menus = { bar: [tools.group], context: tools.group.items, commands: tools.commands };
 * ```
 */
export function cellTools({
  merge,
}: {
  /** Optional replacement for the strict merge action on every configured surface. */
  merge?: MenuCommand["run"];
} = {}): {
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
    {
      id: "mergeCells",
      label: "Merge cells",
      enabled,
      run: merge ?? ((ctx) => layout(ctx, true)),
    },
    {
      id: "unmergeCells",
      label: "Unmerge cells",
      enabled,
      run: (ctx) => layout(ctx, false),
    },
  ];
  return {
    group: { label: "Cells", items: commands.map((c) => c.id) },
    commands,
  };
}
