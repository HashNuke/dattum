import { arrowDelta } from "./keys.js";
import { bindCellEditing, bindDraft } from "./cell-edit.js";
import { bindWorksheetMenus, type WorksheetMenuOptions } from "./menus.js";
import { bindCopy } from "./copy.js";
import { sizeTable } from "./resize.js";
import { bindRangeDrag } from "./drag.js";
import {
  address,
  copyWorksheetText,
  type WorkbookPresenter,
} from "@dattam/core";

/** Size of the visible window and the host-owned controller. At most 10,000 visible cells. */
export type WorksheetOptions = {
  presenter: WorkbookPresenter;
  rows: number;
  columns: number;
  /** Opt into the default menu surfaces with true, or supply a layout and commands. */
  menus?: boolean | WorksheetMenuOptions;
  /** Bind independent display preferences with bindWorksheetView and @dattam/dom/view.css. */
  view?: typeof import("./view.js").bindWorksheetView;
  /** Supply bindFormulaHighlights to color the two native formula editors. */
  highlight?: typeof import("./formula-highlights.js").bindFormulaHighlights;
};

/**
 * Mount a worksheet with a value editor, rectangular clipboard review and history.
 * Import @dattam/dom/style.css for the default styles.
 * @returns A cleanup function. The caller retains ownership of the presenter.
 */
export function mountWorksheet(
  host: HTMLElement,
  {
    presenter: p,
    rows,
    columns,
    menus,
    highlight,
    view: bindView,
  }: WorksheetOptions,
) {
  const doc = host.ownerDocument;
  const root = doc.createElement("div");
  root.className = "dattam-sheet";
  const bar = doc.createElement("div");
  bar.className = "dattam-value-bar";
  const label = doc.createElement("strong");
  const field = doc.createElement("textarea");
  field.rows = 1;
  field.ariaLabel = "Cell value";
  bar.append(label, field);
  function button(text: string, click: () => void) {
    const node = doc.createElement("button");
    node.type = "button";
    node.textContent = text;
    node.onclick = () => {
      click();
      if (p.getSnapshot().mode === "edit") field.focus();
      else focusCell();
    };
    bar.append(node);
    return node;
  }
  const apply = button("Apply", () => p.commit());
  const undo = button("Undo", p.undo);
  const redo = button("Redo", p.redo);
  undo.className = redo.className = "dattam-history-action";
  const confirm = button("Confirm paste", p.confirmPaste);
  const cancel = button("Cancel", p.cancel);
  const error = doc.createElement("div");
  error.role = "alert";
  const preview = doc.createElement("div");
  preview.role = "status";
  const viewport = doc.createElement("div");
  viewport.className = "dattam-viewport";
  const grid = doc.createElement("table");
  grid.className = "dattam";
  grid.role = "grid";
  viewport.append(grid);
  const menuHost = doc.createElement("div");
  if (menus) root.append(menuHost);
  root.append(bar, error, preview, viewport);
  const releaseMenus = menus
    ? bindWorksheetMenus(menuHost, grid, p, menus === true ? {} : menus)
    : undefined;
  const head = grid.createTHead().insertRow();
  head.append(doc.createElement("th"));
  const body = grid.createTBody();
  // Keep the moving edge visible without pulling a scrolled header back to
  // the row that happened to have keyboard focus.
  function reveal(target: Element, axis?: "row" | "column") {
    if (!viewport.clientWidth) return;
    const cell = target.getBoundingClientRect();
    const bounds = viewport.getBoundingClientRect();
    const corner = head.cells[0].getBoundingClientRect();
    if (axis !== "row")
      viewport.scrollLeft += Math.min(
        Math.floor(cell.left - corner.right),
        Math.max(0, Math.ceil(cell.right - bounds.left - viewport.clientWidth)),
      );
    if (axis !== "column")
      viewport.scrollTop += Math.min(
        Math.floor(cell.top - corner.bottom),
        Math.max(
          0,
          Math.ceil(cell.bottom - bounds.top - viewport.clientHeight),
        ),
      );
  }
  function focusCell() {
    const { wholeColumns, wholeRows } = p.getSnapshot();
    const active = body.querySelector<HTMLElement>('td[tabindex="0"]');
    active?.focus({ preventScroll: wholeColumns || wholeRows });
    if (!wholeColumns && !wholeRows && active) reveal(active);
  }
  let previousBand: ReturnType<typeof p.getSnapshot>["band"] | undefined;
  let origin = { row: 0, column: 0 };
  const sizing = sizeTable(grid, p);
  function render() {
    const state = p.getSnapshot(),
      view = p.project(rows, columns, origin);
    origin = view.origin;
    label.textContent = view.label;
    field.readOnly = !view.actions.edit;
    if (field.value !== state.draft) field.value = state.draft;
    undo.disabled = !view.actions.undo;
    redo.disabled = !view.actions.redo;
    apply.disabled = !view.actions.apply;
    confirm.hidden = !view.actions.confirm;
    cancel.hidden = state.mode === "navigate";
    error.textContent = state.error;
    const show = (v: unknown) =>
      v === undefined
        ? "blank"
        : (typeof v === "string" ? "text" : typeof v) + " " + JSON.stringify(v);
    preview.textContent = state.paste
      ? state.paste.length +
        " changes · " +
        state.paste
          .slice(0, 8)
          .map(
            (c) => address(c) + " " + show(c.previous) + " → " + show(c.value),
          )
          .join(" · ") +
        (state.paste.length > 8 ? " …" : "")
      : "";
    grid.ariaLabel = view.name;
    const sheetChanged = grid.dataset.sheetId !== state.sheetId;
    grid.dataset.sheetId = state.sheetId;
    function header(
      th: HTMLTableCellElement,
      text: string,
      index: number,
      row = false,
    ) {
      // A separate tap target stops touch browsers from snapping taps on
      // the heading to its nearby, independently draggable separator.
      const caption = doc.createElement("span");
      caption.textContent = text;
      th.replaceChildren(caption);
      th.scope = row ? "row" : "col";
      th.dataset[row ? "row" : "column"] = String(index);
      const { range } = state;
      const selected = row
        ? state.wholeRows && state.band.hasRow(index)
        : state.wholeColumns &&
          index >= range.column &&
          index < range.column + range.columns;
      th.ariaSelected = String(selected);
      th.title =
        "Select " +
        (row ? "row " : "column ") +
        text +
        (row ? " (Shift+Space)" : " (Ctrl+Space)");
      th.onclick = caption.onclick = (e) => {
        if (e.target !== e.currentTarget) return;
        if (state.mode === "edit") {
          const saved = p.commit();
          // A synchronous commit observer may unmount or switch sheets.
          if (
            root.parentNode !== host ||
            p.getSnapshot().sheetId !== state.sheetId
          )
            return;
          if (!saved) {
            (grid.querySelector("textarea") ?? field).focus();
            return;
          }
        }
        if (row) p.selectRow(index, e.shiftKey);
        else p.selectColumn(index, e.shiftKey);
        focusCell();
      };
    }
    while (head.cells.length > view.headers.length + 1) head.deleteCell(-1);
    view.headers.forEach((text, i) => {
      const th = head.cells[i + 1] ?? head.appendChild(doc.createElement("th"));
      header(th, text, view.origin.column + i);
    });
    while (body.rows.length > view.rows.length) body.deleteRow(-1);
    view.rows.forEach(({ row, cells }, i) => {
      const tr = body.rows[i] ?? body.insertRow();
      const th = tr.cells[0] ?? tr.appendChild(doc.createElement("th"));
      header(th, String(row + 1), row, true);
      while (tr.cells.length > cells.length + 1) tr.deleteCell(-1);
      cells.forEach(
        (
          { column, text, selected, active, edges, appearance, covered, span },
          j,
        ) => {
          const cell = tr.cells[j + 1] ?? tr.insertCell();
          cell.hidden = !!covered;
          cell.rowSpan = span?.rows ?? 1;
          cell.colSpan = span?.columns ?? 1;
          // Windowing reuses td elements. Remove prior appearance when the source changes.
          if (appearance || cell.dataset.styled) {
            const css = cell.style;
            const family = appearance?.fontFamily;
            css.fontFamily = family
              ? '"' +
                family +
                '", ' +
                (family === "Courier New"
                  ? "monospace"
                  : family === "Georgia" || family === "Times New Roman"
                    ? "serif"
                    : "sans-serif")
              : "";
            css.fontSize = appearance?.fontSize
              ? appearance.fontSize + "pt"
              : "";
            css.fontStyle = appearance?.italic ? "italic" : "";
            css.textDecoration = appearance?.underline ? "underline" : "";
            css.fontWeight = appearance?.bold ? "700" : "";
            css.color = appearance?.color ?? "";
            css.backgroundColor = appearance?.fill ?? "";
            css.boxShadow = appearance?.border
              ? "inset 0 0 0 1px " + appearance.border
              : "";
            css.textAlign = appearance?.align ?? "";
            css.whiteSpace = appearance?.wrap ? "pre-wrap" : "";
            css.overflowWrap = appearance?.wrap ? "anywhere" : "";
            if (appearance) cell.dataset.styled = "true";
            else delete cell.dataset.styled;
          }
          cell.dataset.row = String(row);
          cell.dataset.column = String(column);
          if (edges !== undefined) cell.dataset.edges = edges;
          else delete cell.dataset.edges;
          cell.tabIndex = active ? 0 : -1;
          cell.ariaSelected = String(selected);
          if (cell.textContent !== text && !cell.firstElementChild)
            cell.textContent = text;
          cell.onclick = (e) => {
            if (state.mode !== "navigate") {
              if (state.mode === "edit") field.focus();
              else focusCell();
              return;
            }
            if (e.shiftKey) p.extend({ row, column });
            else p.select({ row, column });
            focusCell();
          };
        },
      );
    });
    grid.style.setProperty(
      "--dattam-digits",
      String(String(view.origin.row + view.rows.length).length),
    );
    sizing.render(
      state.sheetId,
      (i) => String(view.rows[i].row),
      (i) => String(view.origin.column + i),
      view.widths,
    );
    // A menu or host can change the heading selection without keyboard
    // movement. Reveal the moving edge only on a new band, so an undo,
    // a size preview or an unrelated edit never resets a manual scroll.
    const { wholeRows, wholeColumns, band } = state;
    if ((wholeColumns || wholeRows) && band !== previousBand) {
      const header = wholeRows
        ? body.rows[band.extent.row - origin.row]?.cells[0]
        : head.cells[1 + band.extent.column - origin.column];
      if (header) reveal(header, wholeRows ? "row" : "column");
    }
    previousBand = band;
    // A remount restores the selection but has no scroll position. A sheet
    // switch inherits the other sheet's offsets. Scroll only our viewport,
    // leaving the host page and its current keyboard focus untouched.
    // Let synchronous host layout effects install their menus before measuring.
    if (sheetChanged)
      queueMicrotask(() => {
        if (!root.isConnected || grid.dataset.sheetId !== state.sheetId) return;
        viewport.scrollLeft = viewport.scrollTop = 0;
        const active = body.querySelector('td[tabindex="0"]');
        if (active) reveal(active);
      });
  }
  const lineBreak = bindDraft(field, p);
  field.onkeydown = (e) => {
    if (e.isComposing) return;
    if (e.key === "Escape") {
      e.preventDefault();
      p.cancel();
      focusCell();
    }
    if (lineBreak(e)) return;
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      if (p.commit()) focusCell();
    }
  };
  grid.onpaste = (e) => {
    const data = e.clipboardData;
    if (!data?.types.includes("text/plain")) return;
    e.preventDefault();
    p.previewPaste(data.getData("text/plain"));
  };
  grid.onkeydown = (e) => {
    if (e.isComposing) return;
    const key = e.key.toLowerCase(),
      state = p.getSnapshot();
    const delta = arrowDelta(key);
    if (key === "escape") p.cancel();
    else if (state.mode === "review" && key === "enter") p.confirmPaste();
    else if (state.mode !== "navigate") return;
    else if (
      key === " " &&
      !e.metaKey &&
      !e.altKey &&
      e.ctrlKey !== e.shiftKey &&
      e.target instanceof doc.defaultView!.HTMLTableCellElement
    ) {
      if (e.shiftKey) p.selectRow(state.extent.row);
      else p.selectColumn(state.extent.column);
    } else if ((e.ctrlKey || e.metaKey) && (key === "z" || key === "y")) {
      if (key === "y" || e.shiftKey) p.redo();
      else p.undo();
    } else if (delta) p.move(...delta, e.shiftKey);
    else return;
    e.preventDefault();
    focusCell();
  };
  host.append(root);
  render();
  const releaseEditing = bindCellEditing(grid, p, focusCell, field, reveal);
  const releaseHighlights = highlight?.(root, p);
  const stop = p.subscribe(render);
  const releaseView = bindView?.(root, p);
  const releaseCopy = bindCopy(grid, () => copyWorksheetText(p).text);
  const releaseDrag = bindRangeDrag(
    grid,
    (td) => ({
      row: Number(td.dataset.row),
      column: Number(td.dataset.column),
    }),
    (pos, extend) => {
      if (p.getSnapshot().mode !== "navigate") return;
      if (extend) p.extend(pos);
      else p.select(pos);
      focusCell();
    },
    (rows, columns) => {
      if (p.getSnapshot().mode !== "navigate") return false;
      const before = p.getSnapshot().band.extent;
      if (rows) p.move(rows, 0, true);
      if (columns) p.move(0, columns, true);
      const after = p.getSnapshot().band.extent;
      return before.row !== after.row || before.column !== after.column;
    },
  );
  return () => {
    releaseView?.();
    releaseHighlights?.();
    releaseEditing();
    releaseMenus?.();
    sizing.dispose();
    releaseCopy();
    releaseDrag();
    stop();
    field.onbeforeinput = field.oninput = null;
    field.onkeydown = null;
    grid.onkeydown = null;
    grid.onpaste = null;
    root
      .querySelectorAll<HTMLElement>("button,td,th,th span")
      .forEach((node) => {
        node.onclick = null;
        node.ondblclick = null;
      });
    root.remove();
  };
}
