import { sizeTable } from "./resize.js";
import { handleLineBreak } from "./newline.js";
import { bindRangeDrag } from "./drag.js";
import {
  createGridPresenter,
  type Cell,
  type Editor,
  type GridPresenter,
  type GridSnapshot,
} from "@dattam/core";

const arrows = {
  ArrowLeft: "left",
  ArrowRight: "right",
  ArrowDown: "down",
  ArrowUp: "up",
} as const;

/**
 * Append a table to a host. Import `@dattam/dom/style.css` for the default styles.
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
  grid.className = "dattam";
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
        if (e.target === td)
          view.send({
            type: "select",
            extend: e.shiftKey,
            position: { row, column },
          });
      };
      td.ondblclick = (e) => {
        if (e.target === td)
          view.send({ type: "beginEdit", position: { row, column } });
      };
    }
  }
  function cellAt({ row, column }: Cell) {
    return body.rows[row].cells[column + 1];
  }
  grid.onkeydown = (e) => {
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
  const releaseDrag = bindRangeDrag(
    grid,
    (td) => ({
      row: (td.parentNode as HTMLTableRowElement).sectionRowIndex,
      column: td.cellIndex - 1,
    }),
    (position, extend) => view.send({ type: "select", position, extend }),
  );
  return () => {
    sizing.dispose();
    releaseDrag();
    off();
    input.onblur = null;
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
