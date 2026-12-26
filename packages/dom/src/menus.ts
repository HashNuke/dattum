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
  const ribbon = mountRibbon(host, grid, model, status, signal);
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
  const activeCell = () => grid.querySelector<HTMLElement>('td[tabindex="0"]');
  let popup: HTMLElement | undefined,
    openIndex = -1;
  function close() {
    popup?.remove();
    popup = undefined;
    if (openIndex >= 0)
      buttons[openIndex].setAttribute("aria-expanded", "false");
    openIndex = -1;
  }
  function focusBar(i: number) {
    const current = (i + buttons.length) % buttons.length;
    buttons.forEach((b, j) => (b.tabIndex = current === j ? 0 : -1));
    buttons[current].focus();
    return current;
  }
  function open(i: number, x?: number, y?: number, last = false) {
    close();
    status.textContent = "";
    const origin = i < 0 ? "context" : "bar";
    const anchor = i < 0 ? activeCell() : buttons[i];
    if (!anchor) return;
    const bounds = anchor.getBoundingClientRect();
    const snapshot = p.getSnapshot(),
      items = model.items(origin, i);
    if (!items.length || snapshot !== p.getSnapshot()) return;
    const menu = doc.createElement("div");
    menu.className = "dattam-popup";
    menu.setAttribute("role", "menu");
    menu.setAttribute("aria-label", i < 0 ? "Selection" : model.bar[i].label);
    popup = menu;
    openIndex = i;
    if (i >= 0) anchor.setAttribute("aria-expanded", "true");
    const actions: HTMLButtonElement[] = [];
    for (const { id, label, disabled } of items) {
      if (id === null) {
        const line = doc.createElement("div");
        line.setAttribute("role", "separator");
        menu.append(line);
        continue;
      }
      const b = doc.createElement("button");
      b.type = "button";
      b.tabIndex = -1;
      b.setAttribute("role", "menuitem");
      b.setAttribute("aria-disabled", String(disabled));
      b.textContent = label;
      b.onclick = () => {
        if (disabled || popup !== menu) return;
        close();
        const prior = activeCell();
        prior?.focus();
        if (p.getSnapshot() !== snapshot) return;
        void model
          .run(id, origin)
          .catch((error) => {
            if (!signal.aborted)
              status.textContent =
                error instanceof Error ? error.message : "Command failed";
          })
          .finally(() => ribbon?.update());
        if (prior && doc.activeElement === prior && !signal.aborted)
          activeCell()?.focus();
      };
      actions.push(b);
      menu.append(b);
    }
    menu.onkeydown = (e) => {
      const n = actions.indexOf(doc.activeElement as HTMLButtonElement);
      if (e.key === "Tab") {
        close();
        anchor.focus();
        return;
      }
      if (e.key === "Escape") {
        close();
        anchor.focus();
      } else if (e.key === "Home") actions[0].focus();
      else if (e.key === "End") actions.at(-1)!.focus();
      else if (e.key === "ArrowUp" || e.key === "ArrowDown")
        actions[
          (n + actions.length + (e.key === "ArrowUp" ? -1 : 1)) % actions.length
        ].focus();
      else if (i >= 0 && (e.key === "ArrowLeft" || e.key === "ArrowRight"))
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
    actions[last ? actions.length - 1 : 0].focus({ preventScroll: true });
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
      if (openIndex === i) close();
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
        activeCell()?.focus();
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
  grid.addEventListener(
    "keydown",
    (e) => {
      if (
        p.getSnapshot().mode !== "navigate" ||
        !(e.target as Element).matches("td")
      )
        return;
      if (e.key === "F10" && !e.shiftKey && buttons.length) focusBar(0);
      else if (
        (e.key === "ContextMenu" || (e.key === "F10" && e.shiftKey)) &&
        model.context.length
      )
        open(-1);
      else return;
      e.preventDefault();
    },
    { signal },
  );
  function outside(e: Event) {
    if (
      !popup ||
      popup.contains(e.target as Node) ||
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
    refresh: () => ribbon?.update(),
  });
}
