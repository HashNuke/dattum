import { mountRibbon } from "./ribbon.js";
import {
  createWorksheetMenus,
  type WorkbookPresenter,
  type WorksheetMenuConfig,
} from "@dattam/core";

/**
 * Install a command bar in a host and context actions on a worksheet grid.
 * Cells expose data-row, data-column and aria-selected. Return cleanup for unmount.
 * Use an empty bar or context list to mount just one surface.
 */
export function bindWorksheetMenus(
  host: HTMLElement,
  grid: HTMLTableElement,
  p: WorkbookPresenter,
  options: WorksheetMenuConfig = {},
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
  bar.setAttribute("role", "menubar");
  bar.setAttribute("aria-label", "Worksheet");
  status.setAttribute("role", "status");
  const tabs = doc.createElement("div");
  tabs.className = "dattam-tabs";
  if (model.bar.length) tabs.append(bar);
  if (model.bar.length || model.ribbon.length) host.append(tabs);
  host.append(status);
  function focusCell() {
    const cell = activeCell();
    const state = p.getSnapshot();
    cell?.focus({ preventScroll: state.wholeColumns || state.wholeRows });
    return cell;
  }
  const ribbon = mountRibbon(
    host,
    grid,
    model,
    status,
    signal,
    focusCell,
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
    toggle.setAttribute("aria-expanded", "true");
    toggle.title = "Show or hide the Home ribbon";
    toggle.onclick = () => {
      close();
      ribbon.root.hidden = !ribbon.root.hidden;
      toggle.setAttribute("aria-expanded", String(!ribbon.root.hidden));
    };
    tabs.prepend(toggle);
  }
  const surface = grid.closest<HTMLElement>(".dattam-sheet") ?? grid;
  // Both editors mirror the same draft, but each has its own caret.
  let editingField: HTMLTextAreaElement | undefined;
  const activeCell = () =>
    p.getSnapshot().mode === "edit"
      ? editingField?.isConnected
        ? editingField
        : (grid.querySelector("textarea") ?? surface.querySelector("textarea"))
      : grid.querySelector<HTMLElement>('td[tabindex="0"]');
  let popup: HTMLElement | undefined, expanded: HTMLButtonElement | undefined;
  function close() {
    const restore =
      popup?.contains(doc.activeElement) && expanded?.dataset.command
        ? expanded
        : undefined;
    popup?.remove();
    popup = undefined;
    expanded?.setAttribute("aria-expanded", "false");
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
    }[] =
      control?.choices?.map((choice) => ({
        ...choice,
        id: control.id,
        disabled: false,
      })) ?? items;
    const menu = doc.createElement("div");
    menu.className = "dattam-popup";
    menu.setAttribute("role", "menu");
    menu.setAttribute(
      "aria-label",
      control?.label ?? (i < 0 ? "Selection" : model.bar[i].label),
    );
    popup = menu;
    expanded = trigger ?? buttons[i];
    expanded?.setAttribute("aria-expanded", "true");
    const actions: HTMLButtonElement[] = [];
    let selected = 0;
    for (const { id, label, disabled, key, swatch } of entries) {
      if (id === null) {
        const line = doc.createElement("div");
        line.setAttribute("role", "separator");
        menu.append(line);
        continue;
      }
      const b = doc.createElement("button");
      b.type = "button";
      b.tabIndex = -1;
      b.setAttribute("role", key ? "menuitemradio" : "menuitem");
      if (key) {
        b.setAttribute("aria-label", label);
        b.setAttribute("aria-checked", String(key === control?.current));
        if (key === control?.current) selected = actions.length;
        if (swatch) b.style.setProperty("--swatch", swatch);
      }
      b.setAttribute("aria-disabled", String(disabled));
      b.textContent = label;
      b.onclick = () => {
        if (disabled || popup !== menu) return;
        close();
        const prior = focusCell();
        if (p.getSnapshot() !== snapshot) return;
        void model
          .run(id, origin, key ? { key, snapshot } : undefined)
          .catch((error) => {
            if (!signal.aborted)
              status.textContent =
                error instanceof Error ? error.message : "Command failed";
          })
          .finally(() => ribbon?.update());
        if (prior && doc.activeElement === prior && !signal.aborted)
          focusCell();
      };
      actions.push(b);
      menu.append(b);
    }
    menu.onkeydown = (e) => {
      const n = actions.indexOf(doc.activeElement as HTMLButtonElement);
      if (e.key === "Tab" || e.key === "Escape") {
        close();
        if (origin === "context") focusCell();
        else anchor.focus();
        if (e.key === "Tab") return;
      } else if (e.key === "Home") actions[0].focus();
      else if (e.key === "End") actions.at(-1)!.focus();
      else if (e.key === "ArrowUp" || e.key === "ArrowDown")
        actions[
          (n + actions.length + (e.key === "ArrowUp" ? -1 : 1)) % actions.length
        ].focus();
      else if (
        !trigger &&
        i >= 0 &&
        (e.key === "ArrowLeft" || e.key === "ArrowRight")
      )
        open(focusBar(i + (e.key === "ArrowLeft" ? -1 : 1)));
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
    b.setAttribute("role", "menuitem");
    b.setAttribute("aria-haspopup", "menu");
    b.setAttribute("aria-expanded", "false");
    b.onclick = () => {
      focusBar(i);
      if (expanded === b) close();
      else open(i);
    };
    b.onkeydown = (e) => {
      if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
        close();
        focusBar(i + (e.key === "ArrowRight" ? 1 : -1));
      } else if (e.key === "ArrowDown" || e.key === "ArrowUp")
        open(i, undefined, undefined, e.key === "ArrowUp");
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
        "td[data-row][data-column]",
      ) as HTMLElement | null;
      if (
        !cell ||
        !model.context.length ||
        p.getSnapshot().mode !== "navigate" ||
        cell.closest("table") !== grid
      )
        return;
      e.preventDefault();
      if (cell.getAttribute("aria-selected") !== "true")
        p.select({
          row: Number(cell.dataset.row),
          column: Number(cell.dataset.column),
        });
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
        if (e.target instanceof win.HTMLTextAreaElement)
          editingField = e.target;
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
  win.addEventListener("blur", close, { signal });
  win.addEventListener("resize", close, { signal });
  const off = p.subscribe(() => {
    editingField = undefined;
    close();
    ribbon?.update();
    status.textContent = "";
  });
  function dispose() {
    off();
    controller.abort();
    model.dispose();
    close();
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
          expanded.getAttribute("aria-disabled") === "true")
      )
        close();
    },
  });
}
