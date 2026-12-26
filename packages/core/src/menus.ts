import { homeRibbon, ribbonActions } from "./ribbon.js";
import { copyWorksheetText } from "./copy-workbook.js";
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
  /** Keep a non-writing navigation action available from the menu bar
   * during cell editing and paste review. Default false. Context and
   * ribbon commands still require navigation mode. */
  whileEditing?: boolean;
  /** Reflect the selection state of a toggle. */
  pressed?: (context: MenuContext) => boolean | "mixed";
  /** Execute against the owning presenter with the current selection and originating surface. */
  run: (
    context: MenuContext &
      Readonly<{
        presenter: WorkbookPresenter;
        /** Supplied by the menu controller. Check after an asynchronous decision
         * so unmounting a surface cancels a pending command. */
        closed?: () => boolean;
      }>,
  ) => void | Promise<void>;
}>;
/** An ordered ribbon option. Keys must be unique and cannot equal "mixed" or "custom". */
export type MenuChoice = Readonly<{
  key: string;
  label: string;
  /** Optional six-digit RGB color. Keep the label meaningful without color. */
  swatch?: string;
}>;
/** A trusted single-choice Home control. Reuse it across presenters and hosts. */
export type MenuChoiceCommand = Readonly<
  Pick<MenuCommand, "id" | "label" | "enabled"> & {
    choices: readonly MenuChoice[];
    /** A listed key, "mixed" for differing values, "custom" for a uniform unlisted value, or undefined for the default. */
    current: (context: MenuContext) => string | undefined;
    /** Apply one listed choice against the snapshot from when the menu opened. */
    choose: (
      context: MenuContext &
        Readonly<{ choice: string; presenter: WorkbookPresenter }>,
    ) => void | Promise<void>;
  }
>;
type Command = MenuCommand | MenuChoiceCommand;
/** An option with the exact presenter state used to open its menu. */
export type MenuSelection = Readonly<{
  key: string;
  snapshot: MenuContext["snapshot"];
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
  commands?: readonly Command[];
}>;
/** Clipboard effects supplied by the embedding environment. */
export type MenuClipboard = Readonly<{
  /** Read plain text for a paste preview. */
  read?: () => Promise<string>;
  /** Send serialized selection text to the clipboard. */
  write?: (text: string) => Promise<void>;
}>;
/** Validate a host command and capture its immutable descriptor before binding.
 * The menu model calls this automatically. Adapters should also call it before
 * wrapping live callbacks. Throws for malformed or ambiguous commands.
 */
export function defineMenuCommand(command: Command): Command {
  const { id, label, enabled } = command;
  if (
    !id.trim() ||
    !label.trim() ||
    (enabled !== undefined && typeof enabled !== "function")
  )
    throw Error("Invalid menu command");
  if ("choices" in command) {
    const { choices, current, choose } = command;
    if (
      !Array.isArray(choices) ||
      !choices.length ||
      typeof current !== "function" ||
      typeof choose !== "function" ||
      "run" in command ||
      "pressed" in command
    )
      throw Error("Invalid choice command");
    const seen = new Set(["mixed", "custom"]);
    const list = Array.from(choices, ({ key, label, swatch }: MenuChoice) => {
      if (
        typeof key !== "string" ||
        !key.trim() ||
        seen.has(key) ||
        typeof label !== "string" ||
        !label.trim() ||
        (swatch !== undefined &&
          (typeof swatch !== "string" || !/^#[0-9a-f]{6}$/i.test(swatch)))
      )
        throw Error("Invalid menu choice");
      seen.add(key);
      return Object.freeze({ key, label, swatch });
    });
    return Object.freeze({
      id,
      label,
      enabled,
      choices: Object.freeze(list),
      current,
      choose,
    });
  } else {
    const { run, pressed, whileEditing } = command;
    if (
      typeof run !== "function" ||
      (whileEditing !== undefined && typeof whileEditing !== "boolean") ||
      (pressed !== undefined && typeof pressed !== "function") ||
      "current" in command ||
      "choose" in command
    )
      throw Error("Invalid menu command");
    return Object.freeze({ id, label, enabled, run, pressed, whileEditing });
  }
}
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
  const registry = new Map<string, Command>();
  function register(command: Command) {
    const checked = defineMenuCommand(command);
    if (registry.has(checked.id)) throw Error("Duplicate menu command");
    registry.set(checked.id, checked);
  }
  function copy(format: "tsv" | "csv") {
    return async () => {
      const text = copyWorksheetText(p, format).text;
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
  function validate(ids: MenuGroup["items"], allowChoices = false) {
    const list = Array.from(ids);
    if (
      list.some((id, i) =>
        id === null
          ? !i || i === list.length - 1 || list[i - 1] === null
          : !registry.has(id) ||
            (!allowChoices && "choices" in registry.get(id)!),
      )
    )
      throw Error("Invalid menu layout");
    return Object.freeze(list);
  }
  const groups = (layout: readonly MenuGroup[], allowChoices = false) =>
      Object.freeze(
        layout.map(({ label, items }) => {
          if (!label.trim() || !items.length) throw Error("Empty menu");
          return Object.freeze({ label, items: validate(items, allowChoices) });
        }),
      ),
    bar = groups(config.bar ?? worksheetMenus.bar),
    ribbon = groups(
      config.ribbon === true ? homeRibbon : (config.ribbon ?? []),
      true,
    ),
    context = validate(config.context ?? worksheetMenus.context);
  function available(c: Command, ctx: MenuContext) {
    if (
      disposed ||
      busy ||
      (ctx.snapshot.mode !== "navigate" &&
        !(ctx.origin === "bar" && "run" in c && c.whileEditing)) ||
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
        const choices = "choices" in command ? command.choices : undefined;
        let pressed, current;
        if (!busy && !disposed) {
          busy = true;
          try {
            if ("choices" in command) {
              const value = command.current(ctx);
              if (
                value === undefined ||
                value === "custom" ||
                command.choices.some((item) => item.key === value)
              )
                current = value;
              else {
                current = "mixed";
                if (typeof value !== "string")
                  void Promise.resolve(value).catch(() => {});
              }
            } else if (command.pressed) {
              const value = command.pressed(ctx);
              if (value === "mixed" || typeof value === "boolean")
                pressed = value;
              else void Promise.resolve(value).catch(() => {});
            }
          } catch {
            if (choices) current = "mixed";
          } finally {
            busy = false;
          }
        }
        return {
          id,
          label: command.label,
          pressed,
          choices,
          current,
          disabled: !available(command, ctx),
        };
      });
    },
    /** Recheck availability and execute once. Pass a selection only for a choice command.
     * Rejects stale snapshots and unlisted keys. Paste still requires presenter confirmation. */
    async run(
      id: string,
      origin: MenuContext["origin"],
      selection?: MenuSelection,
    ) {
      const command = registry.get(id);
      const key = selection?.key,
        target = selection?.snapshot;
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
        ("choices" in command
          ? origin !== "ribbon" ||
            target !== ctx.snapshot ||
            !command.choices.some((c) => c.key === key)
          : selection !== undefined) ||
        !available(command, ctx) ||
        ctx.snapshot !== p.getSnapshot()
      )
        throw Error("Menu command unavailable");
      busy = true;
      try {
        if ("choices" in command)
          await command.choose(
            Object.freeze({ ...ctx, choice: key!, presenter: p }),
          );
        else
          await command.run(
            Object.freeze({ ...ctx, presenter: p, closed: () => disposed }),
          );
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
