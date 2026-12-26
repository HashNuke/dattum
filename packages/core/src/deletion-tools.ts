import { reviewLines, type DeletionSummary } from "./deletion.js";
import type { MenuCommand, MenuGroup } from "./menus.js";
import type { ReferencePolicy } from "./structural.js";

/** Menu configuration for a host that can confirm destructive changes. */
export type DeletionOptions = Readonly<{
  /** Disclose the affected lines and loss before resolving true. Reject or
   * return false to cancel. No prompt is requested for unused space. */
  confirm: (summary: DeletionSummary) => boolean | Promise<boolean>;
  /** Optional per-cell authorization, also rechecked at undo and redo. */
  policy?: ReferencePolicy;
}>;

/**
 * Compose deletion commands with the host's Edit or context menu. Commands
 * use the selection at invocation and revalidate it after confirmation.
 * Closing the menu controller while waiting invalidates the action.
 * @example
 * ```ts
 * const del = deletionTools({confirm:showDeletionDialog});
 * const menus = {bar:[del.group],context:del.group.items,commands:del.commands};
 * ```
 */
export function deletionTools({ confirm, policy }: DeletionOptions): {
  group: MenuGroup;
  commands: readonly MenuCommand[];
} {
  if (typeof confirm !== "function")
    throw Error("Provide a deletion confirmation.");
  function command(axis: "row" | "column"): MenuCommand {
    const row = axis === "row";
    return {
      id: row ? "deleteRows" : "deleteColumns",
      label: row ? "Delete rows" : "Delete columns",
      enabled: ({ snapshot }) =>
        snapshot.canEditCells &&
        !(row ? snapshot.wholeColumns : snapshot.wholeRows),
      async run({ presenter, snapshot, closed }) {
        if (presenter.getSnapshot() !== snapshot)
          throw Error("Selection changed");
        const review = reviewLines(presenter, axis, policy, closed);
        try {
          if (review.summary.changed)
            review.commit(await confirm(review.summary));
        } finally {
          review.cancel();
        }
      },
    };
  }
  const commands = [command("row"), command("column")];
  return {
    group: { label: "Delete", items: commands.map((c) => c.id) },
    commands,
  };
}
