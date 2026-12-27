import { Eye, EyeOff, Menu, Plus } from "lucide";
import {
  worksheetTabs,
  type MenuCommand,
  type SheetVisibilityCommands,
  type WorkbookPresenter,
} from "@dattum/core";
import { artwork } from "./artwork.js";
import { sheetPicker } from "./sheet-picker.js";

/** Optional host integration for an authored editor or a navigable viewer. */
export type SheetStripOptions = Readonly<{
  /** Supply the same sheetCommand used by Insert → Sheet. Disabled by default. */
  add?: MenuCommand;
  /** Share the commands returned by `sheetVisibilityCommands` with the View
   * menu. Show these actions below the All sheets list. No actions by default.
   * The host owns the hidden-sheet chooser. Abort that chooser on unmount. */
  visibility?: SheetVisibilityCommands;
  /** Short explanation for a disabled Add button, e.g. for an imported file. */
  unavailable?: string;
  /** Save the outgoing viewport before switching to a different sheet by ID. */
  beforeSwitch?: (outgoing: string) => void;
  /** Return focus to the grid after a successful change of active sheet. */
  onActivate?: (sheetId: string) => void;
  /** Temporarily defer document changes and return a function to release the hold. */
  hold?: () => () => void;
  /** Report rejected commands to a host notice. By default use an inline alert. */
  onError?: (error: unknown) => void;
}>;

/**
 * Append Add, All sheets and scrollable worksheet buttons to a host.
 * Only visible worksheets appear in the tab strip and picker.
 * Import `@dattum/dom/sheets.css`. The caller owns the presenter. Invoke
 * refresh after changing external command availability. Dispose the binding
 * before releasing the presenter to close the picker and release its hold.
 *
 * @example
 * const strip = bindSheetStrip(footer, presenter, { add: sheetCommand(sheets, presenter) });
 * strip.refresh();
 * strip.dispose();
 */
export function bindSheetStrip(
  host: HTMLElement,
  p: WorkbookPresenter,
  options: SheetStripOptions = {},
): {
  /** Recheck external command availability after host state changes.
   * Workbook and selection changes already refresh the strip automatically. */
  refresh(): void;
  /** Close the picker, release any hold and remove this strip and its listeners.
   * Safe to call repeatedly. The host still owns the presenter. */
  dispose(): void;
} {
  const doc = host.ownerDocument,
    win = doc.defaultView!;
  const nav = doc.createElement("nav"),
    track = doc.createElement("div"),
    alert = doc.createElement("div");
  nav.className = "dattum-sheets";
  nav.setAttribute("aria-label", "Worksheets");
  alert.setAttribute("role", "alert");
  alert.className = "dattum-sheets-error";
  alert.hidden = true;
  function button(label: string) {
    const b = doc.createElement("button");
    b.type = "button";
    b.setAttribute("aria-label", label);
    b.title = label;
    return b;
  }
  const add = button("Add sheet"),
    all = button("All sheets");
  add.append(artwork(doc, Plus));
  all.append(artwork(doc, Menu));
  all.setAttribute("aria-haspopup", "dialog");
  all.setAttribute("aria-expanded", "false");
  nav.append(add, all, track);
  host.append(nav, alert);

  type Snapshot = ReturnType<WorkbookPresenter["getSnapshot"]>;
  let disposed = false,
    adding = false;
  let previous: Snapshot | undefined;
  // DOM child indices follow visible tabs, independent of file positions.
  let tabs: ReturnType<typeof worksheetTabs> = [];
  let current: HTMLButtonElement | undefined;
  let modal:
    | { snapshot: Snapshot; close: () => void; refreshActions?: () => void }
    | undefined;
  const closed = () => disposed || p.isDisposed();
  function error(reason: unknown) {
    if (closed()) return;
    if (options.onError) options.onError(reason);
    else {
      alert.hidden = false;
      alert.textContent =
        reason instanceof Error ? reason.message : "Sheet operation failed.";
    }
  }
  function canAdd(snapshot: Snapshot) {
    const { add } = options;
    if (!add || adding || modal || snapshot.mode !== "navigate") return false;
    try {
      return !add.enabled || add.enabled({ origin: "bar", snapshot }) === true;
    } catch {
      return false;
    }
  }
  function live(snapshot: Snapshot) {
    return (
      !closed() && snapshot.mode === "navigate" && p.getSnapshot() === snapshot
    );
  }
  function choose(snapshot: Snapshot, id: string) {
    if (
      !live(snapshot) ||
      id === snapshot.sheetId ||
      !tabs.some((s) => s.id === id)
    )
      return;
    alert.hidden = true;
    alert.textContent = "";
    try {
      options.beforeSwitch?.(snapshot.sheetId);
      if (!live(snapshot)) return;
      p.activate(id);
      if (
        !closed() &&
        p.getSnapshot().mode === "navigate" &&
        p.getSnapshot().sheetId === id
      )
        options.onActivate?.(id);
    } catch (e) {
      error(e);
    }
  }

  function reveal() {
    if (!current) return;
    const tab = current.getBoundingClientRect(),
      box = track.getBoundingClientRect();
    if (tab.left < box.left) track.scrollLeft += tab.left - box.left;
    else if (tab.right > box.right) track.scrollLeft += tab.right - box.right;
  }
  function refresh() {
    if (closed()) return;
    const snapshot = p.getSnapshot();
    if (modal && modal.snapshot !== snapshot) {
      modal.close();
      return;
    }
    modal?.refreshActions?.();
    const { book, mode, sheetId } = snapshot;
    add.disabled = !canAdd(snapshot);
    add.title = add.disabled
      ? (options.unavailable ?? "Add sheet unavailable")
      : "Add sheet";
    all.disabled = mode !== "navigate";
    const sheets = book.sheets,
      prior = previous?.book.sheets;
    const rebuild =
      !prior ||
      (prior !== sheets &&
        (prior.length !== sheets.length ||
          sheets.some(
            (s, i) =>
              s.id !== prior[i].id ||
              s.name !== prior[i].name ||
              s.visibility !== prior[i].visibility,
          )));
    if (rebuild) {
      tabs = worksheetTabs(snapshot);
      track.replaceChildren(
        ...tabs.map(({ id, label }) => {
          const tab = button(label);
          tab.textContent = label;
          tab.onclick = () => {
            if (!closed() && !modal && tab.parentNode === track)
              choose(p.getSnapshot(), id);
          };
          return tab;
        }),
      );
    }
    const moved = rebuild || previous?.sheetId !== sheetId;
    if (moved || mode !== previous?.mode) {
      tabs.forEach(({ id }, index) => {
        const tab = track.children[index] as HTMLButtonElement;
        tab.disabled = mode !== "navigate";
        tab.setAttribute("aria-pressed", String(id === sheetId));
        if (id === sheetId) current = tab;
      });
    }
    previous = snapshot;
    if (moved) reveal();
  }
  add.onclick = () => {
    if (closed() || !options.add) return;
    const snapshot = p.getSnapshot();
    if (!canAdd(snapshot) || !live(snapshot)) return;
    alert.hidden = true;
    alert.textContent = "";
    adding = add.disabled = true;
    function done() {
      if (closed()) return;
      const next = p.getSnapshot();
      if (
        next.mode === "navigate" &&
        next.revision === snapshot.revision + 1 &&
        next.book.sheets.length === snapshot.book.sheets.length + 1 &&
        next.book.sheets.at(-1)?.id === next.sheetId
      )
        options.onActivate?.(next.sheetId);
    }
    function finish() {
      adding = false;
      refresh();
    }
    try {
      const result = options.add.run({
        origin: "bar",
        snapshot,
        presenter: p,
        closed,
      });
      if (result) {
        void result.then(done).catch(error).finally(finish);
        return;
      }
      done();
    } catch (e) {
      error(e);
    }
    finish();
  };
  // Keep the tab order unchanged. The optional actions live inside the
  // explicit All sheets dialog and never add hidden labels to its list.
  function appendVisibility(
    dialog: HTMLDialogElement,
    snapshot: Snapshot,
    finish: () => boolean,
  ) {
    const controls = options.visibility;
    if (!controls) return;
    const footer = doc.createElement("footer");
    footer.className = "dattum-sheet-actions";
    const updates: (() => void)[] = [];
    function addAction(command: MenuCommand, hide: boolean) {
      const action = button(command.label);
      action.append(artwork(doc, hide ? EyeOff : Eye), command.label);
      if (!hide) action.setAttribute("aria-haspopup", "dialog");
      const enabled = () =>
        !command.enabled ||
        command.enabled({ origin: "bar", snapshot }) === true;
      updates.push(() => {
        try {
          action.disabled = !enabled();
        } catch {
          action.disabled = true;
        }
      });
      action.onclick = () => {
        // Releasing a document hold or restoring focus can replace this view.
        if (
          action.disabled ||
          !dialog.open ||
          !action.isConnected ||
          modal?.close !== finish
        )
          return;
        if (!finish() || !live(snapshot) || modal) return;
        try {
          if (!enabled()) return;
          alert.hidden = true;
          alert.textContent = "";
          if (hide) options.beforeSwitch?.(snapshot.sheetId);
          if (!live(snapshot)) return;
          const result = command.run({
            presenter: p,
            snapshot,
            origin: "bar",
            closed,
          });
          function done() {
            if (!hide || closed()) return;
            const after = p.getSnapshot();
            if (
              after.revision === snapshot.revision + 1 &&
              after.mode === "navigate" &&
              after.sheetId !== snapshot.sheetId
            )
              options.onActivate?.(after.sheetId);
          }
          if (result) void result.then(done).catch(error);
          else done();
        } catch (reason) {
          error(reason);
        }
      };
      footer.append(action);
    }
    if (controls.hide) {
      addAction(controls.hide, true);
      if (tabs.length === 1) {
        const note = doc.createElement("p");
        note.textContent =
          "Keep one worksheet visible. Add or show another sheet first.";
        footer.append(note);
      }
    }
    addAction(controls.show, false);
    dialog.append(footer);
    return () => {
      for (const update of updates) update();
    };
  }
  all.onclick = () => {
    if (closed() || modal) return;
    const snapshot = p.getSnapshot();
    if (!live(snapshot)) return;
    let release: (() => void) | undefined;
    const picker = sheetPicker(all, snapshot, finish);
    function finish(id?: string): boolean {
      if (modal?.close !== finish) return false;
      modal = undefined;
      all.setAttribute("aria-expanded", "false");
      picker.dispose();
      try {
        release?.();
      } catch (reason) {
        error(reason);
        return false;
      } finally {
        refresh();
      }
      if (!live(snapshot) || modal) return false;
      if (id === undefined || id === snapshot.sheetId)
        all.focus({ preventScroll: true });
      else choose(snapshot, id);
      return true;
    }
    try {
      release = options.hold?.();
      if (!live(snapshot)) {
        release?.();
        return;
      }
      const refreshActions = appendVisibility(picker.dialog, snapshot, finish);
      modal = { snapshot, close: finish, refreshActions };
      host.append(picker.dialog);
      all.setAttribute("aria-expanded", "true");
      refresh();
      if (modal?.close === finish) picker.show();
    } catch (e) {
      finish();
      error(e);
    }
  };
  const observer = win.ResizeObserver && new win.ResizeObserver(reveal);
  observer?.observe(track);
  const stop = p.subscribe(refresh);
  refresh();
  return {
    refresh,
    dispose() {
      if (disposed) return;
      disposed = true;
      stop();
      observer?.disconnect();
      modal?.close();
      nav.remove();
      alert.remove();
    },
  };
}
