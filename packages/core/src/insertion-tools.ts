import { entryPermission } from "./authored.js";
import { cellTarget } from "./cell-tools.js";
import { commitWorksheet, entrySession } from "./formula-session.js";
import type { MenuCommand, MenuGroup } from "./menus.js";
import {
  referenceActions,
  type Insertion,
  type ReferencePolicy,
} from "./structural.js";

type Axis = Insertion["axis"];
type Context = Parameters<MenuCommand["run"]>[0];

// Selection coordinates alone cannot detect another listener moving the
// perpendicular focus of a row or column. The presenter publishes once for
// each actual change. Stop on any notification beyond the one we initiated.
function insertAndSelect(
  { presenter: p, snapshot }: Pick<Context, "presenter" | "snapshot">,
  session: ReturnType<typeof entrySession>,
  axis: Axis,
  start: number,
  count: number,
  write: () => number,
) {
  let updates = 0;
  const stop = p.subscribe(() => {
    updates++;
  });
  try {
    const revision = commitWorksheet(p, session, snapshot, write);
    if (
      session.closed() ||
      updates !== revision - snapshot.revision ||
      p.getSnapshot().revision !== revision ||
      session.entry.editor.getWorkbook() !== p.getSnapshot().book
    )
      return;
    updates = 0;
    if (snapshot.wholeRows || snapshot.wholeColumns) {
      const select = axis === "row" ? p.selectRow : p.selectColumn;
      if (select(start) && count > 1 && updates === 1 && !session.closed())
        select(start + count - 1, true);
      return;
    }
    const area = snapshot.formatRange;
    const first = { row: area.row, column: area.column, [axis]: start };
    p.select(first);
    // Reselecting the active coordinate is a no-op, even after a previously
    // blocked band selection. Dismiss its warning before extending the span.
    if (!updates && p.getSnapshot().error) p.cancel();
    if (updates <= 1 && !session.closed() && area.rows * area.columns > 1)
      p.extend({
        row: first.row + area.rows - 1,
        column: first.column + area.columns - 1,
      });
  } finally {
    stop();
  }
}

function insert(
  { presenter, snapshot }: Context,
  axis: Axis,
  after: boolean,
  policy?: ReferencePolicy,
) {
  const session = entrySession(presenter, snapshot);
  const { entry } = session;
  if (axis === "row" ? snapshot.wholeColumns : snapshot.wholeRows)
    throw Error("Select " + axis + "s or a range of cells.");
  const area = cellTarget(snapshot);
  const count = axis === "row" ? area.rows : area.columns;
  const before = area[axis] + (after ? count : 0);
  if (before + count > (axis === "row" ? 1048576 : 16384))
    throw Error("Insertion would extend outside the worksheet.");
  // Use a separate review slot. An unavailable or no-op command must not
  // consume a pending reference proposal in another host surface.
  const review = entryPermission(entry.editor, entry).references(
    referenceActions,
  );
  insertAndSelect({ presenter, snapshot }, session, axis, before, count, () => {
    const preview = review.previewReferences(
      {
        kind: "insert",
        axis,
        before,
        count,
        sheetId: snapshot.sheetId,
        revision: snapshot.revision,
      },
      policy,
    );
    if (!snapshot.canEditFormulas && preview.formulas.length)
      throw Error("Enable formula editing before moving or changing formulas.");
    return review.commitReferences(preview.token);
  });
}

/**
 * Compose Insert commands for an authored worksheet. The displayed height
 * or width determines the count. The commands move stored data and references
 * in one history step, then select the inserted cells. A genuinely empty
 * insertion only moves selection. Permissions are rechecked on commit and undo.
 *
 * Supply a reference policy when the host restricts writes or has unsupported
 * external metadata. Formula movements and rewrites need formula entry.
 * @example
 * ```ts
 * const tools = insertionTools();
 * const menus = { bar: [tools.group], context: tools.group.items, commands: tools.commands };
 * ```
 */
export function insertionTools({ policy }: { policy?: ReferencePolicy } = {}): {
  group: MenuGroup;
  commands: readonly MenuCommand[];
} {
  function command(
    id: string,
    label: string,
    axis: Axis,
    after: boolean,
  ): MenuCommand {
    return {
      id,
      label,
      enabled: ({ snapshot }) =>
        snapshot.canEditCells &&
        !(axis === "row" ? snapshot.wholeColumns : snapshot.wholeRows),
      run: (ctx) => insert(ctx, axis, after, policy),
    };
  }
  const commands = [
    command("insertRowsAbove", "Insert rows above", "row", false),
    command("insertRowsBelow", "Insert rows below", "row", true),
    command("insertColumnsLeft", "Insert columns left", "column", false),
    command("insertColumnsRight", "Insert columns right", "column", true),
  ];
  return {
    group: { label: "Insert", items: commands.map((c) => c.id) },
    commands,
  };
}
