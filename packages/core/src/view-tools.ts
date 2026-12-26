import type { MenuCommand, MenuGroup } from "./menus.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

const levels = [50, 75, 100, 125, 150, 200] as const;
/** Worksheet scale as an integer percentage. Browser zoom remains independent. */
export type WorksheetZoom = (typeof levels)[number];

/** Local display preferences. The formula bar may be shown temporarily for a pending edit. */
export type WorksheetDisplay = Readonly<{
  zoom: WorksheetZoom;
  gridlines: boolean;
  formulaBar: boolean;
}>;

function check(p: WorkbookPresenter) {
  if (p.isDisposed()) throw Error("Presenter disposed");
}

function createView(p: WorkbookPresenter) {
  let state: WorksheetDisplay = Object.freeze({
    zoom: 100,
    gridlines: true,
    formulaBar: true,
  });
  const listeners = new Set<() => void>();
  function set<K extends keyof WorksheetDisplay>(
    key: K,
    value: WorksheetDisplay[K],
  ) {
    check(p);
    if (
      key === "zoom"
        ? !levels.includes(value as WorksheetZoom)
        : typeof value !== "boolean"
    )
      throw Error("Invalid worksheet " + key);
    if (state[key] === value) return;
    state = Object.freeze({ ...state, [key]: value });
    // A handler may detach a second surface or change another setting.
    // Always notify from the latest snapshot, never a captured patch.
    for (const listener of [...listeners]) {
      if (!listeners.has(listener) || p.isDisposed()) continue;
      try {
        listener();
      } catch (error) {
        console.error("Worksheet view subscription failed", error);
      }
    }
  }

  function action(
    id: string,
    label: string,
    pressed: () => boolean,
    apply: () => void,
  ): MenuCommand {
    const whileEditing = id !== "formulaBar";
    return Object.freeze({
      id: "view:" + id,
      label,
      whileEditing,
      pressed,
      enabled: ({ snapshot }) =>
        !p.isDisposed() && p.getSnapshot() === snapshot,
      run({ presenter, snapshot, closed }) {
        check(p);
        // A host-supplied lifecycle check may itself change the target.
        const expected = state;
        if (
          presenter !== p ||
          closed?.() ||
          expected !== state ||
          snapshot !== p.getSnapshot() ||
          (!whileEditing && snapshot.mode !== "navigate")
        )
          throw Error("Worksheet view changed");
        apply();
      },
    } satisfies MenuCommand);
  }

  const commands = Object.freeze([
    action(
      "gridlines",
      "Gridlines",
      () => state.gridlines,
      () => set("gridlines", !state.gridlines),
    ),
    action(
      "formulaBar",
      "Formula bar",
      () => state.formulaBar,
      () => set("formulaBar", !state.formulaBar),
    ),
    ...levels.map((level) =>
      action(
        "zoom" + level,
        "Zoom " + level + "%",
        () => state.zoom === level,
        () => set("zoom", level),
      ),
    ),
  ]);
  const items: (string | null)[] = commands.map((c) => c.id);
  items.splice(2, 0, null);
  const group: MenuGroup = Object.freeze({
    label: "View",
    items: Object.freeze(items),
  });
  return Object.freeze({
    /** The View menu, including toggles and six absolute zoom choices. */
    group,
    /** Commands bound to this presenter. Use the same presenter for the menu. */
    commands,
    /** Read the last published display preferences. */
    getSnapshot: () => state,
    /** Subscribe to changes. Call the returned cleanup before releasing the view. */
    subscribe(listener: () => void) {
      check(p);
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    /** Set an absolute zoom percentage. Unsupported levels throw before updating. */
    setZoom: (zoom: WorksheetZoom) => set("zoom", zoom),
    /** Toggle the default cell grid, retaining authored borders and selection. */
    setGridlines: (visible: boolean) => set("gridlines", visible),
    /** Set the bar visibility preference. Pending edits and confirmations remain accessible. */
    setFormulaBar: (visible: boolean) => set("formulaBar", visible),
  });
}
const views = new WeakMap<WorkbookPresenter, ReturnType<typeof createView>>();

/**
 * Read or change display settings on one workbook presenter. Initially both
 * toggles are on and zoom is 100%. Settings survive sheet changes and remounts.
 * They never enter the workbook, history or file. Create another presenter
 * for independent preferences. Changing settings after disposal throws.
 * @example
 * ```ts
 * const view = viewTools(presenter);
 * const menus = { bar: [view.group], commands: view.commands };
 * view.setZoom(125);
 * ```
 */
export function viewTools(presenter: WorkbookPresenter) {
  check(presenter);
  let controller = views.get(presenter);
  if (!controller) views.set(presenter, (controller = createView(presenter)));
  return controller;
}
