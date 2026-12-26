import { arrowDelta } from "./keys.js";
import { mountRibbon } from "./ribbon.js";
import {
  createWorksheetMenus,
  type WorkbookPresenter,
  type WorksheetMenuConfig,
} from "@dattam/core";

/** Headless menu configuration with an optional DOM toolbar presentation. */
export type WorksheetMenuOptions = WorksheetMenuConfig & {
  /** Supply createWorksheetToolbar() to switch between compact and grouped layouts. */
  toolbar?: ReturnType<typeof import("./toolbar.js").createWorksheetToolbar>;
};

/**
 * Install a command bar in a host and context actions on a worksheet grid.
 * Cells expose data-row, data-column and aria-selected. Headings expose only
 * their own axis and aria-selected. Return cleanup for unmount.
 * Use an empty bar or context list to mount just one surface.
 */
export function bindWorksheetMenus(
  host: HTMLElement,
  grid: HTMLTableElement,
  p: WorkbookPresenter,
  options: WorksheetMenuOptions = {},
) {
  const doc = grid.ownerDocument,
    win = doc.defaultView!;
  const controller = new win.AbortController(),
    { signal } = controller;
  const model = createWorksheetMenus(
    p,
    {
      read: () => win.navigator.clipboard.readText(),
      write: (text) => win.navigator.clipboard.writeText(text),
    },
    options,
  );
  const bar = doc.createElement("div"),
    status = doc.createElement("div");
  bar.className = "dattam-menubar";
  bar.role = "menubar";
  bar.ariaLabel = "Worksheet";
  status.role = "status";
  const tabs = doc.createElement("div");
  tabs.className = "dattam-tabs";
  if (model.bar.length) tabs.append(bar);
  if (model.bar.length || model.ribbon.length) host.append(tabs);
  host.append(status);
  function focusCell(preserve = false) {
    const cell = activeCell();
    const state = p.getSnapshot();
    cell?.focus({
      preventScroll: preserve || state.wholeColumns || state.wholeRows,
    });
    return cell;
  }
  // All surfaces move focus before running a command. A host focus handler
  // can change the target, so compare against the pre-focus selection.
  async function invoke(
    id: string,
    origin: Parameters<typeof model.run>[1] = "ribbon",
    snapshot = p.getSnapshot(),
    key?: string,
  ) {
    status.textContent = "";
    // A view change preserves a manually scrolled position. Navigation
    // should expose the destination even if it is already selected.
    const prior = focusCell(id.startsWith("view:"));
    if (p.getSnapshot() !== snapshot) return;
    const restore = () => {
      if (
        prior &&
        prior === doc.activeElement &&
        !signal.aborted &&
        p.getSnapshot() !== snapshot
      )
        focusCell();
    };
    try {
      const pending = model.run(
        id,
        origin,
        key ? { key, snapshot } : undefined,
      );
      // Go to moves synchronously. A host action can finish after an await.
      restore();
      await pending;
    } catch (error) {
      if (!signal.aborted)
        status.textContent =
          error instanceof Error ? error.message : "Command failed";
    } finally {
      ribbon?.update();
      restore();
    }
  }
  const ribbon = mountRibbon(
    host,
    grid,
    model,
    status,
    signal,
    focusCell,
    invoke,
    (i, trigger, last) => {
      if (expanded === trigger) close();
      else open(i, undefined, undefined, last, trigger);
    },
  );
  if (ribbon) {
    const toggle = doc.createElement("button");
    toggle.className = "dattam-home";
    toggle.type = "button";
    toggle.textContent = "Home";
    toggle.ariaExpanded = "true";
    toggle.title = "Show or hide the Home ribbon";
    toggle.onclick = () => {
      close();
      ribbon.root.hidden = !ribbon.root.hidden;
      toggle.ariaExpanded = String(!ribbon.root.hidden);
    };
    tabs.prepend(toggle);
  }
  const detach =
    ribbon && options.toolbar?.attach(tabs, ribbon.root, p, close, grid);
  const surface = grid.closest<HTMLElement>(".dattam-sheet") ?? grid;
  // Both editors mirror the same draft, but each has its own caret.
  let editingField =
    surface.querySelector<HTMLTextAreaElement>("textarea:focus");
  const activeCell = () =>
    p.getSnapshot().mode === "edit"
      ? editingField?.isConnected
        ? editingField
        : (grid.querySelector("textarea") ?? surface.querySelector("textarea"))
      : grid.querySelector<HTMLElement>('td[tabindex="0"]');
  let updates = 0;
  let popup: HTMLElement | undefined, expanded: HTMLButtonElement | undefined;
  function close() {
    const restore = popup?.contains(doc.activeElement)
      ? (expanded ?? activeCell())
      : undefined;
    popup?.remove();
    popup = undefined;
    if (expanded) expanded.ariaExpanded = "false";
    expanded = undefined;
    if (!signal.aborted) restore?.focus({ preventScroll: true });
  }
  function focusBar(i: number) {
    const current = (i + buttons.length) % buttons.length;
    buttons.forEach((b, j) => (b.tabIndex = current === j ? 0 : -1));
    buttons[current].focus();
    return current;
  }
  function open(
    i: number,
    x?: number,
    y?: number,
    last = false,
    trigger?: HTMLButtonElement,
  ) {
    close();
    status.textContent = "";
    const origin = trigger ? "ribbon" : i < 0 ? "context" : "bar";
    const anchor = trigger ?? (i < 0 ? activeCell() : buttons[i]);
    if (!anchor) return;
    const bounds = anchor.getBoundingClientRect();
    const snapshot = p.getSnapshot(),
      items = model.items(origin, i);
    if (!items.length || snapshot !== p.getSnapshot()) return;
    const control =
      trigger && items.find((item) => item.id === trigger.dataset.command);
    if (trigger && (!control?.choices || control.disabled)) return;
    const entries: {
      id: string | null;
      label: string;
      disabled: boolean;
      key?: string;
      swatch?: string;
      pressed?: boolean | "mixed";
    }[] =
      control?.choices?.map((choice) => ({
        ...choice,
        id: control.id,
        disabled: false,
      })) ?? items;
    const menu = doc.createElement("div");
    menu.className = "dattam-popup";
    menu.role = "menu";
    menu.ariaLabel =
      control?.label ?? (i < 0 ? "Selection" : model.bar[i].label);
    popup = menu;
    expanded = trigger ?? buttons[i];
    if (expanded) expanded.ariaExpanded = "true";
    const actions: HTMLButtonElement[] = [];
    let selected = 0;
    for (const { id, label, disabled, key, swatch, pressed } of entries) {
      if (id === null) {
        const line = doc.createElement("div");
        line.role = "separator";
        menu.append(line);
        continue;
      }
      const b = doc.createElement("button");
      b.type = "button";
      b.tabIndex = -1;
      b.role = key
        ? "menuitemradio"
        : pressed === undefined
          ? "menuitem"
          : "menuitemcheckbox";
      const checked = key ? key === control?.current : pressed;
      if (checked !== undefined) b.ariaChecked = String(checked);
      b.ariaLabel = label;
      if (key && checked) selected = actions.length;
      if (swatch) b.style.setProperty("--swatch", swatch);
      b.ariaDisabled = String(disabled);
      b.textContent = label;
      b.onclick = () => {
        if (disabled || popup !== menu) return;
        close();
        void invoke(id, origin, snapshot, key);
      };
      actions.push(b);
      menu.append(b);
    }
    menu.onkeydown = (e) => {
      const [dy, dx] = arrowDelta(e.key) ?? [];
      const n = actions.indexOf(doc.activeElement as HTMLButtonElement);
      if (e.key === "Tab" || e.key === "Escape") {
        close();
        if (origin === "context") focusCell();
        else anchor.focus();
        if (e.key === "Tab") return;
      } else if (e.key === "Home") actions[0].focus();
      else if (e.key === "End") actions.at(-1)!.focus();
      else if (dy) actions[(n + actions.length + dy) % actions.length].focus();
      else if (!trigger && i >= 0 && dx) open(focusBar(i + dx));
      else return;
      e.preventDefault();
      e.stopPropagation();
    };
    doc.body.append(menu);
    menu.style.left =
      Math.max(
        4,
        Math.min(x ?? bounds.left, win.innerWidth - menu.offsetWidth - 4),
      ) + "px";
    menu.style.top =
      Math.max(
        4,
        Math.min(y ?? bounds.bottom, win.innerHeight - menu.offsetHeight - 4),
      ) + "px";
    const initial = actions[last ? actions.length - 1 : selected];
    initial.focus({ preventScroll: true });
    if (control)
      menu.scrollTop = Math.max(0, initial.offsetTop - menu.clientHeight / 2);
  }
  const buttons = model.bar.map(({ label }, i) => {
    const b = doc.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.tabIndex = i === 0 ? 0 : -1;
    b.role = "menuitem";
    b.ariaHasPopup = "menu";
    b.ariaExpanded = "false";
    b.onclick = () => {
      focusBar(i);
      if (expanded === b) close();
      else open(i);
    };
    b.onkeydown = (e) => {
      const [dy, dx] = arrowDelta(e.key) ?? [];
      if (dx) {
        close();
        focusBar(i + dx);
      } else if (dy) open(i, undefined, undefined, dy < 0);
      else if (e.key === "Escape") {
        close();
        focusCell();
      } else return;
      e.preventDefault();
    };
    bar.append(b);
    return b;
  });
  grid.addEventListener(
    "contextmenu",
    (e) => {
      if (
        (e.target as Element).closest("input,textarea,select,[contenteditable]")
      )
        return;
      const cell = (e.target as Element).closest(
        "td[data-row][data-column],th[data-row],th[data-column]",
      ) as HTMLElement | null;
      if (
        !cell ||
        !model.context.length ||
        p.getSnapshot().mode !== "navigate" ||
        cell.closest("table") !== grid
      )
        return;
      e.preventDefault();
      if (cell.ariaSelected !== "true") {
        const before = updates;
        const { row, column } = cell.dataset;
        // A rejected heading selection (e.g. a split merge) must never
        // open a command against the previously active cells.
        if (row === undefined) {
          if (!p.selectColumn(Number(column))) return;
        } else if (column === undefined) {
          if (!p.selectRow(Number(row))) return;
        } else p.select({ row: Number(row), column: Number(column) });
        // The selection publishes once. An additional publication means a
        // host subscriber redirected the command before we could open it.
        if (signal.aborted || updates > before + 1) return;
      }
      open(-1, e.clientX, e.clientY);
    },
    { signal },
  );
  // Capture before the in-cell editor isolates its own keyboard events.
  // Shift+F10 remains a cell action and native text menus stay intact.
  surface.addEventListener(
    "keydown",
    (e) => {
      if (e.isComposing || e.defaultPrevented) return;
      if (e.key === "F10" && !e.shiftKey && buttons.length) {
        focusBar(0);
      } else if (
        (e.key === "ContextMenu" || (e.key === "F10" && e.shiftKey)) &&
        model.context.length &&
        p.getSnapshot().mode === "navigate" &&
        (e.target as Element).matches("td")
      )
        open(-1);
      else return;
      e.preventDefault();
    },
    { signal, capture: true },
  );
  function outside(e: Event) {
    // Both pointer navigation and F10 should return to the last focused
    // worksheet field, even when the shared draft is published again.
    if (
      e.target instanceof win.HTMLTextAreaElement &&
      surface.contains(e.target)
    )
      editingField = e.target;
    if (
      !popup ||
      popup.contains(e.target as Node) ||
      expanded?.contains(e.target as Node) ||
      bar.contains(e.target as Node)
    )
      return;
    close();
  }
  doc.addEventListener("pointerdown", outside, { signal, capture: true });
  doc.addEventListener("focusin", outside, { signal });
  grid.addEventListener("dattamview", close, { signal });
  win.addEventListener("blur", close, { signal });
  win.addEventListener("resize", close, { signal });
  const off = p.subscribe(() => {
    updates++;
    if (p.getSnapshot().mode !== "edit") editingField = null;
    close();
    ribbon?.update();
    status.textContent = "";
  });
  function dispose() {
    off();
    controller.abort();
    model.dispose();
    close();
    detach?.();
    ribbon?.root.remove();
    tabs.remove();
    status.remove();
  }
  return Object.assign(dispose, {
    /** Refresh ribbon availability and pressed states after host state changes. */
    refresh() {
      const current = expanded?.dataset.current;
      ribbon?.update();
      if (
        current !== undefined &&
        (expanded?.dataset.current !== current ||
          expanded.ariaDisabled === "true")
      )
        close();
    },
  });
}
