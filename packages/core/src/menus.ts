import { homeRibbon, ribbonActions } from "./ribbon.js";
import { copySelection } from "./copy.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

/** Invocation state for a trusted worksheet command. */
export type MenuContext = Readonly<{
  origin: "bar" | "context" | "ribbon";
  snapshot: ReturnType<WorkbookPresenter["getSnapshot"]>;
}>;
/** A trusted host extension. Use namespaced IDs such as app:export. For target-dependent availability read context.snapshot, which reflects a new right-click before host rerenders. */
export type MenuCommand = Readonly<{
  id: string;
  label: string;
  /** Return true synchronously when the command is available for this target. */
  enabled?: (context: MenuContext) => boolean;
  /** Reflect the selection state of a toggle. */
  pressed?: (context: MenuContext) => boolean | "mixed";
  /** Execute the command with the current selection and originating surface. */
  run: (context: MenuContext) => void | Promise<void>;
}>;
/** A menu title with ordered command IDs. Null inserts a divider. */
export type MenuGroup = Readonly<{
  label: string;
  items: readonly (string | null)[];
}>;
/** Omit a surface to use defaults. An empty array hides that surface. */
export type WorksheetMenuConfig = Readonly<{
  bar?: readonly MenuGroup[];
  ribbon?: true | readonly MenuGroup[];
  context?: MenuGroup["items"];
  commands?: readonly MenuCommand[];
}>;
/** Clipboard effects supplied by the embedding environment. */
export type MenuClipboard = Readonly<{
  /** Read plain text for a paste preview. */
  read?: () => Promise<string>;
  /** Send serialized selection text to the clipboard. */
  write?: (text: string) => Promise<void>;
}>;
const edit = Object.freeze(["undo", "redo", null, "copy", "paste"]);
/** Default worksheet menu layouts. Spread these arrays to extend either surface. */
export const worksheetMenus = Object.freeze({
  bar: Object.freeze([
    Object.freeze({
      label: "Edit",
      items: Object.freeze([...edit, "copyCsv"]),
    }),
    Object.freeze({
      label: "Go to",
      items: Object.freeze(["first", "rowStart", "columnStart"]),
    }),
  ]),
  context: edit,
});
/**
 * Resolve menu availability from the current worksheet and run commands by ID.
 * No range is enumerated until copy is invoked. Dispose before releasing the
 * presenter so pending clipboard reads cannot create a stale paste preview.
 */
export function createWorksheetMenus(
  p: WorkbookPresenter,
  clipboard: MenuClipboard,
  config: WorksheetMenuConfig = {},
) {
  let disposed = false,
    busy = false;
  const registry = new Map<string, MenuCommand>();
  function register(command: MenuCommand) {
    const { id, label, enabled, run, pressed } = command;
    if (
      !id.trim() ||
      !label.trim() ||
      registry.has(id) ||
      typeof run !== "function"
    )
      throw Error("Invalid or duplicate menu command");
    registry.set(id, { id, label, enabled, run, pressed });
  }
  function copy(format: "tsv" | "csv") {
    return async () => {
      const text = copySelection(p, { format }).text;
      try {
        if (!clipboard.write) throw Error();
        await clipboard.write(text);
      } catch {
        throw Error(
          "Clipboard unavailable. Use the keyboard copy shortcut for plain text.",
        );
      }
    };
  }
  register({
    id: "undo",
    label: "Undo",
    enabled: (c) => c.snapshot.canUndo,
    run: p.undo,
  });
  register({
    id: "redo",
    label: "Redo",
    enabled: (c) => c.snapshot.canRedo,
    run: p.redo,
  });
  register({ id: "copy", label: "Copy", run: copy("tsv") });
  register({ id: "copyCsv", label: "Copy as CSV", run: copy("csv") });
  register({
    id: "paste",
    label: "Paste",
    async run({ snapshot }) {
      let text: string;
      try {
        if (!clipboard.read) throw Error();
        text = await clipboard.read();
      } catch {
        throw Error("Clipboard unavailable. Press Ctrl+V or ⌘V in the grid.");
      }
      if (disposed || p.getSnapshot() !== snapshot)
        throw Error("Paste cancelled because the target changed");
      p.previewPaste(text);
    },
  });
  register({
    id: "first",
    label: "Cell A1",
    run: () => p.select({ row: 0, column: 0 }),
  });
  register({
    id: "rowStart",
    label: "Start of row",
    run: ({ snapshot }) => p.select({ ...snapshot.selection, column: 0 }),
  });
  register({
    id: "columnStart",
    label: "Top of column",
    run: ({ snapshot }) => p.select({ ...snapshot.selection, row: 0 }),
  });
  if (config.ribbon) for (const cmd of ribbonActions(p)) register(cmd);
  for (const cmd of config.commands ?? []) register(cmd);
  function validate(ids: MenuGroup["items"]) {
    const list = Array.from(ids);
    if (
      list.some((id, i) =>
        id === null
          ? !i || i === list.length - 1 || list[i - 1] === null
          : !registry.has(id),
      )
    )
      throw Error("Invalid menu layout");
    return Object.freeze(list);
  }
  const groups = (layout: readonly MenuGroup[]) =>
      Object.freeze(
        layout.map(({ label, items }) => {
          if (!label.trim() || !items.length) throw Error("Empty menu");
          return Object.freeze({ label, items: validate(items) });
        }),
      ),
    bar = groups(config.bar ?? worksheetMenus.bar),
    ribbon = groups(
      config.ribbon === true ? homeRibbon : (config.ribbon ?? []),
    ),
    context = validate(config.context ?? worksheetMenus.context);
  function available(c: MenuCommand, ctx: MenuContext) {
    if (
      disposed ||
      busy ||
      ctx.snapshot.mode !== "navigate" ||
      ctx.snapshot !== p.getSnapshot()
    )
      return false;
    busy = true;
    try {
      const answer = c.enabled === undefined ? true : c.enabled(ctx);
      if (typeof answer !== "boolean") {
        void Promise.resolve(answer).catch(() => {});
        return false;
      }
      return answer && !disposed && ctx.snapshot === p.getSnapshot();
    } catch {
      return false;
    } finally {
      busy = false;
    }
  }
  return {
    bar,
    ribbon,
    context,
    /** Resolve labels and disabled states when a popup opens. */
    items(origin: MenuContext["origin"], index = 0) {
      const list =
        origin === "context"
          ? context
          : ((origin === "bar" ? bar : ribbon)[index]?.items ?? []);
      const ctx = Object.freeze({ origin, snapshot: p.getSnapshot() });
      return list.map((id) => {
        if (id === null) return { id: null, label: "", disabled: true };
        const command = registry.get(id)!;
        let pressed;
        if (!busy && !disposed && command.pressed) {
          busy = true;
          try {
            const value = command.pressed(ctx);
            if (value === "mixed" || typeof value === "boolean")
              pressed = value;
            else void Promise.resolve(value).catch(() => {});
          } catch {
            pressed = undefined;
          } finally {
            busy = false;
          }
        }
        return {
          id,
          label: command.label,
          pressed,
          disabled: !available(command, ctx),
        };
      });
    },
    /** Recheck availability and execute once. A paste requires presenter confirmation. */
    async run(id: string, origin: MenuContext["origin"]) {
      const command = registry.get(id);
      const linked =
        origin === "context"
          ? context.includes(id)
          : (origin === "bar" ? bar : ribbon).some((group) =>
              group.items.includes(id),
            );
      const ctx = Object.freeze({ origin, snapshot: p.getSnapshot() });
      if (
        !linked ||
        !command ||
        !available(command, ctx) ||
        ctx.snapshot !== p.getSnapshot()
      )
        throw Error("Menu command unavailable");
      busy = true;
      try {
        await command.run(ctx);
      } finally {
        busy = false;
      }
    },
    /** Invalidate pending reads and refuse future commands. */
    dispose() {
      disposed = true;
    },
  };
}
