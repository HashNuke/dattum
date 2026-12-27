import { useLayoutEffect, useMemo, useState } from "react";
import {
  sheetVisibilityCommands,
  SheetVisibilityError,
  type FeedbackMessage,
  type MenuCommand,
  type SheetVisibilityActions,
  type SheetVisibilityCommands,
  type WorkbookPresenter,
} from "@dattum/core";
import { chooseHiddenSheet } from "@dattum/dom";

type Host = {
  blocked?: () => boolean;
  hold?: () => () => void;
  notify?: (message: FeedbackMessage) => void;
};

// Both callbacks can publish to outside subscribers. Once the operation has
// settled, neither feedback nor cleanup can change its outcome.
function afterCommand(callback: () => void) {
  try {
    void Promise.resolve(callback()).catch(() => undefined);
  } catch {
    // The edit has already settled.
  }
}

/** Keep one set of commands for the menu, tab strip and file details.
 * A new workbook must never inherit an open chooser from the previous one.
 * A pending file import may finish while the native dialog is open, so hold
 * the active document until its answer has been checked and applied.
 */
export function useSheetVisibility(
  p: WorkbookPresenter,
  actions: SheetVisibilityActions | undefined,
  options: Host = {},
) {
  const [choosing, setChoosing] = useState(false);
  const binding = useMemo(() => {
    if (!actions) return;
    const visibility = actions;
    let host: Host | undefined;
    let pending: AbortController | undefined;
    const commands = sheetVisibilityCommands(
      actions,
      p,
      async (search) => {
        const controller = pending!;
        const stop = p.subscribe(() => controller.abort());
        try {
          const id = await chooseHiddenSheet(
            document.body,
            search,
            controller.signal,
          );
          // Nothing was requested. Another view can still apply its own Show
          // before the command resolves. Never offer Undo for that view's edit.
          if (id === undefined) controller.abort();
          return id;
        } finally {
          stop();
        }
      },
      () => !host || !!host.blocked?.(),
    );
    function connect(command: MenuCommand, hide: boolean): MenuCommand {
      return {
        ...command,
        enabled: (context) => !pending && command.enabled?.(context) === true,
        async run(context) {
          if (!host || pending) throw new SheetVisibilityError("unavailable");
          const controller = (pending = new AbortController());
          const closed = () =>
            controller.signal.aborted || !!context.closed?.();
          let release: (() => void) | undefined;
          try {
            const hidden = visibility.getSnapshot().hidden;
            if (!hide) {
              setChoosing(true);
              release = host.hold?.();
            }
            if (closed()) return;
            await command.run({ ...context, closed });
            if (closed() || !host || p.isDisposed()) return;
            const after = visibility.getSnapshot();
            if (
              after.revision === context.snapshot.revision + 1 &&
              after.hidden === hidden + (hide ? 1 : -1)
            ) {
              afterCommand(() =>
                host?.notify?.({
                  severity: "info",
                  undoRevision: after.revision,
                  undoLabel: hide ? "Undo hide sheet" : "Undo show sheet",
                  summary: hide
                    ? "Worksheet hidden. Use View → Hidden sheets to show it."
                    : "Worksheet shown. Select its tab to open it.",
                }),
              );
            }
          } finally {
            if (pending === controller) {
              pending = undefined;
              if (!hide && host) setChoosing(false);
            }
            if (release) afterCommand(release);
          }
        },
      };
    }
    const shared: SheetVisibilityCommands = {
      ...(commands.hide && { hide: connect(commands.hide, true) }),
      show: connect(commands.show, false),
    };
    return {
      commands: shared,
      update(value: Host) {
        host = value;
      },
      dispose() {
        host = undefined;
        pending?.abort();
        pending = undefined;
      },
    };
  }, [actions, p]);
  useLayoutEffect(() => {
    binding?.update(options);
  });
  useLayoutEffect(() => {
    setChoosing(false);
    return () => binding?.dispose();
  }, [binding]);
  return { commands: binding?.commands, choosing };
}
