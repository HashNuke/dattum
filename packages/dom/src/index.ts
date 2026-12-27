import { bindGridCopy } from "./copy.js";
import { sortHeader } from "./sort.js";
import { sizeTable } from "./resize.js";
import { handleLineBreak } from "./newline.js";
import { bindRangeDrag } from "./drag.js";
import {
  createGridPresenter,
  type Cell,
  type Editor,
  type GridPresenter,
  type GridSnapshot,
} from "@dattum/core";

const arrows = {
  ArrowLeft: "left",
  ArrowRight: "right",
  ArrowDown: "down",
  ArrowUp: "up",
} as const;

/**
 * Append a table to a host. Import `@dattum/dom/style.css` for the default styles.
 * @param supplied - Optional host-owned presenter for this editor. Its draft survives unmount.
 * @returns Detach the table and dispose only the internally created presenter.
 * @example
 * ```ts
 * const unmount = mountGrid(host, editor);
 * // When the host closes, release the view subscription.
 * unmount();
 * ```
 */
export function mountGrid(
  host: HTMLElement,
  editor: Editor,
  supplied?: GridPresenter,
) {
  if (supplied && supplied.editor !== editor)
    throw Error("Presenter belongs to a different editor");
  const view = supplied ?? createGridPresenter(editor);
  const doc = host.ownerDocument;
  const grid = doc.createElement("table");
  const { headers, rows, label } = view.getSnapshot();
  grid.className = "dattum";
  grid.setAttribute("role", "grid");
  grid.setAttribute("aria-label", label);
  const head = grid.createTHead().insertRow();
  head.append(doc.createElement("th"));
  for (const title of headers) {
    const th = doc.createElement("th");
    th.scope = "col";
    th.textContent = title;
    head.append(th);
  }
  const body = grid.createTBody();
  // Pointerdown precedes blur. A sorted edit may move the row under the
  // pointer before the browser delivers click or the first drag event.
  function identify(td: HTMLTableCellElement) {
    const row = (td.parentNode as HTMLTableRowElement).sectionRowIndex;
    const { data } = editor.getState();
    return {
      row,
      column: td.cellIndex - 1,
      id: data.kind === "table" ? data.rows[row].id : undefined,
    };
  }
  function locate({ row, column, id }: ReturnType<typeof identify>) {
    const { data } = editor.getState();
    if (data.kind === "table" && data.rows[row]?.id !== id)
      row = data.rows.findIndex((r) => r.id === id);
    return { row, column };
  }
  let pressed: ReturnType<typeof identify> | undefined;
  let clicked: ReturnType<typeof identify> | undefined;
  grid.onpointerdown = (e) => {
    const td = e.target as HTMLTableCellElement;
    pressed = td.tagName === "TD" && e.isPrimary ? identify(td) : undefined;
  };
  for (let row = 0; row < rows; row++) {
    const tr = body.insertRow();
    const th = doc.createElement("th");
    th.scope = "row";
    th.textContent = String(row + 1);
    tr.append(th);
    for (let column = 0; column < headers.length; column++) {
      const td = tr.insertCell();
      td.tabIndex = -1;
      td.setAttribute("role", "gridcell");
      td.onclick = (e) => {
        if (e.target !== td) return;
        const pointer = e.detail ? pressed : undefined;
        pressed = undefined;
        const sameCell = clicked?.row === row && clicked.column === column;
        if (e.detail !== 2 || !sameCell) clicked = pointer ?? identify(td);
        view.send({
          type: "select",
          extend: e.shiftKey,
          position: locate(clicked ?? identify(td)),
        });
      };
      td.ondblclick = (e) => {
        if (e.target === td)
          view.send({
            type: "beginEdit",
            position: locate(e.detail && clicked ? clicked : identify(td)),
          });
      };
    }
  }
  function cellAt({ row, column }: Cell) {
    return body.rows[row].cells[column + 1];
  }
  grid.onkeydown = (e) => {
    if (head.contains(e.target as Node)) return;
    if (
      e.target === input ||
      e.isComposing ||
      e.metaKey ||
      e.ctrlKey ||
      e.altKey
    )
      return;
    if (Object.hasOwn(arrows, e.key))
      view.send({
        type: "navigate",
        extend: e.shiftKey,
        direction: arrows[e.key as keyof typeof arrows],
      });
    else if (e.key === "Enter" || e.key === "F2")
      view.send({ type: "beginEdit" });
    else if (e.key.length === 1) view.send({ type: "beginEdit", text: e.key });
    else return;
    e.preventDefault();
  };

  const input = doc.createElement("textarea");
  input.rows = 1;
  function update() {
    view.send({ type: "changeDraft", text: input.value });
  }
  function commit(blur: boolean) {
    update();
    view.send({ type: "commit", blur });
  }
  input.oninput = update;
  input.onkeydown = (e) => {
    e.stopPropagation();
    if (e.isComposing) return;
    if (handleLineBreak(input, e, update)) return;
    if (e.key === "Enter" || e.key === "Escape") {
      e.preventDefault();
      if (e.key === "Enter") commit(false);
      else view.send({ type: "cancel" });
    }
  };
  function onBlur() {
    commit(true);
  }
  let previous: GridSnapshot | undefined;
  const sizing = sizeTable(grid, view);
  function render() {
    const state = view.getSnapshot();
    const { display, draft, selection, focus } = state;
    const editing = draft ? cellAt(draft.position) : null;
    const moved = input.parentElement !== editing;
    const restore = moved && !!editing && doc.activeElement === input;
    const start = input.selectionStart,
      end = input.selectionEnd;
    // Reparenting on sort can emit blur. Do not commit the draft as a side effect.
    if (moved && previous?.draft) {
      input.onblur = null;
      const old = previous.draft.position;
      cellAt(old).textContent = display.read(old);
    }
    if (previous?.display !== display) {
      const { data } = editor.getState();
      if (data.kind === "table") {
        data.columns.forEach(({ field, title }, i) => {
          const th = head.cells[i + 1];
          if (!previous) th.textContent = "";
          const button = sortHeader(th, title, field, state.sort);
          // Sorting is allowed during editing. Keep the textarea focused so
          // pointer activation does not turn a reorder into a blur commit.
          button.onmousedown = (e) => {
            if (view.getSnapshot().draft) e.preventDefault();
          };
          button.onclick = () => view.send({ type: "sort", field });
        });
      }
      sizing.render(
        "",
        (i) => (data.kind === "table" ? data.rows[i].id : String(i)),
        (i) => (data.kind === "table" ? data.columns[i].field : String(i)),
      );
      for (let row = 0; row < rows; row++) {
        for (let column = 0; column < headers.length; column++) {
          const cell = { row, column };
          const td = cellAt(cell);
          const value = display.read(cell);
          if (td !== editing && td.textContent !== value)
            td.textContent = value;
        }
      }
    }
    if (previous?.band !== state.band) {
      function paint(position: Cell) {
        const td = cellAt(position);
        const edges = state.band.edges(position);
        if (edges === undefined) {
          td.removeAttribute("aria-selected");
          delete td.dataset.edges;
        } else {
          td.setAttribute("aria-selected", "true");
          td.dataset.edges = edges;
        }
      }
      if (previous) cellAt(previous.band.extent).tabIndex = -1;
      if (state.band.count === 1 && (!previous || previous.band.count === 1)) {
        if (previous) paint(previous.selection);
        paint(selection);
      } else {
        for (let row = 0; row < rows; row++) {
          if (!previous?.band.hasRow(row) && !state.band.hasRow(row)) continue;
          for (let column = 0; column < headers.length; column++)
            paint({ row, column });
        }
      }
      cellAt(state.band.extent).tabIndex = 0;
    }
    if (draft && editing) {
      input.setAttribute("aria-label", draft.label);
      input.setAttribute("aria-invalid", String(!!draft.error));
      if (input.value !== draft.text) input.value = draft.text;
      if (moved) editing.replaceChildren(input);
      input.onblur = onBlur;
    }
    const request = focus !== previous?.focus && previous ? focus : null;
    const began = !previous?.draft && draft;
    const followSelection =
      previous &&
      previous.selection !== selection &&
      doc.activeElement === cellAt(previous.band.extent);
    previous = state;
    if (request?.kind === "cell" || followSelection)
      cellAt(state.band.extent).focus();
    if (restore || request?.kind === "input") {
      input.focus();
      if (restore) input.setSelectionRange(start, end);
      else if (began) {
        if (request?.selectAll) input.select();
        else input.setSelectionRange(input.value.length, input.value.length);
      }
    }
  }
  host.append(grid);
  render();
  const off = view.subscribe(render);
  const releaseCopy = bindGridCopy(grid, view);
  const releaseDrag = bindRangeDrag(grid, identify, (target, extend) =>
    view.send({ type: "select", position: locate(target), extend }),
  );
  return () => {
    sizing.dispose();
    releaseCopy();
    releaseDrag();
    off();
    input.onblur = null;
    input.onkeydown = null;
    input.oninput = null;
    grid.onpointerdown = null;
    grid.onkeydown = null;
    grid.querySelectorAll<HTMLElement>("button,td").forEach((el) => {
      el.onclick = null;
      el.ondblclick = null;
      el.onmousedown = null;
    });
    grid.remove();
    if (!supplied) view.dispose();
  };
}
export { mountWorksheet, type WorksheetOptions } from "./worksheet.js";
export { mountRecords } from "./records.js";
export { createAxis, type Axis } from "./axis.js";

export { bindRangeDrag } from "./drag.js";

export { handleLineBreak } from "./newline.js";

export { bindGridResize, type ResizeTarget } from "./resize.js";

export { bindGridCopy } from "./copy.js";
export { createWorksheetToolbar, type ToolbarLayout } from "./toolbar.js";
export { bindWorksheetMenus, type WorksheetMenuOptions } from "./menus.js";
export { bindCellEditing } from "./cell-edit.js";
export { mountFilterGrid } from "./filter-grid.js";
export { bindWorksheetView } from "./view.js";
export { bindFormulaHighlights } from "./formula-highlights.js";
export { bindFormulaBar, type FormulaBarBinding } from "./formula-bar.js";
export { chooseHiddenSheet } from "./sheet-picker.js";
export { bindSheetStrip, type SheetStripOptions } from "./sheet-strip.js";
export { bindNameBox, type NameBoxOptions } from "./name-box.js";
