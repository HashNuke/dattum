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
          view.send({ type: "select", position: { row, column } });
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
        direction: arrows[e.key as keyof typeof arrows],
      });
    else if (e.key === "Enter" || e.key === "F2")
      view.send({ type: "beginEdit" });
    else if (e.key.length === 1) view.send({ type: "beginEdit", text: e.key });
    else return;
    e.preventDefault();
  };

  const input = doc.createElement("input");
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
    if (previous?.selection !== selection) {
      if (previous) {
        const old = cellAt(previous.selection);
        old.tabIndex = -1;
        old.removeAttribute("aria-selected");
      }
      const active = cellAt(selection);
      active.tabIndex = 0;
      active.setAttribute("aria-selected", "true");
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
      doc.activeElement === cellAt(previous.selection);
    previous = state;
    if (request?.kind === "cell" || followSelection) cellAt(selection).focus();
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
  return () => {
    off();
    input.onblur = null;
    grid.remove();
    if (!supplied) view.dispose();
  };
}
export { mountWorksheet, type WorksheetOptions } from "./worksheet.js";
export { mountRecords } from "./records.js";
export { createAxis, type Axis } from "./axis.js";
