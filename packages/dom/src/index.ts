import {
  address,
  columnName,
  fieldAt,
  readCell,
  SELECT_CELL_COMMAND,
  SET_CELL_COMMAND,
  SET_FIELD_COMMAND,
  type Cell,
  type Editor,
} from "@dattam/core";

/**
 * Append an interactive table to a host. Import `@dattam/dom/style.css` for the default styles.
 * @returns A cleanup function that detaches the view and discards any draft.
 * @example
 * ```ts
 * const unmount = mountGrid(host, editor);
 * // When the host closes, release the view subscription.
 * unmount();
 * ```
 */
export function mountGrid(host: HTMLElement, editor: Editor) {
  const doc = host.ownerDocument;
  const grid = doc.createElement("table");
  grid.className = "dattam";
  grid.setAttribute("role", "grid");
  const { rows, columns, data } = editor.getState();
  grid.setAttribute(
    "aria-label",
    data.kind === "table" ? "Data grid" : "Spreadsheet",
  );
  const head = grid.createTHead().insertRow();
  head.append(doc.createElement("th"));
  for (let column = 0; column < columns; column++) {
    const th = doc.createElement("th");
    th.scope = "col";
    th.textContent =
      data.kind === "table" ? data.columns[column].title : columnName(column);
    head.append(th);
  }
  const body = grid.createTBody();
  let cancelEdit: (() => void) | undefined;
  function cellAt({ row, column }: Cell) {
    return body.rows[row].cells[column + 1];
  }
  function beginEdit(firstKey?: string) {
    const state = editor.getState();
    const { selection, data } = state;
    const td = cellAt(selection);
    const target = data.kind === "table" ? fieldAt(data, selection) : null;
    const input = doc.createElement("input");
    input.setAttribute(
      "aria-label",
      target ? target.id + " " + target.field : address(selection),
    );
    input.value = firstKey ?? readCell(state, selection);
    function finish(commit: boolean, focus: boolean) {
      input.onblur = null;
      cancelEdit = undefined;
      if (commit) {
        if (target)
          editor.dispatchCommand(SET_FIELD_COMMAND, {
            ...target,
            value: input.value,
          });
        else
          editor.dispatchCommand(SET_CELL_COMMAND, {
            ...selection,
            value: input.value,
          });
      }
      td.textContent = readCell(editor.getState(), selection);
      if (focus) cellAt(editor.getState().selection).focus();
    }
    cancelEdit = () => finish(false, false);
    input.onblur = () => finish(true, false);
    input.onkeydown = (e) => {
      e.stopPropagation();
      if (!e.isComposing && (e.key === "Enter" || e.key === "Escape")) {
        e.preventDefault();
        finish(e.key === "Enter", true);
      }
    };
    td.replaceChildren(input);
    input.focus();
    if (firstKey === undefined) input.select();
  }
  function select(cell: Cell) {
    editor.dispatchCommand(SELECT_CELL_COMMAND, cell);
    cellAt(editor.getState().selection).focus();
  }
  for (let row = 0; row < rows; row++) {
    const tr = body.insertRow();
    const th = doc.createElement("th");
    th.scope = "row";
    th.textContent = String(row + 1);
    tr.append(th);
    for (let column = 0; column < columns; column++) {
      const td = tr.insertCell();
      td.tabIndex = -1;
      td.setAttribute("role", "gridcell");
      td.onclick = (e) => {
        if (e.target === td) select({ row, column });
      };
      td.ondblclick = (e) => {
        if (e.target === td) beginEdit();
      };
    }
  }
  grid.onkeydown = (e) => {
    if (e.isComposing || e.metaKey || e.ctrlKey || e.altKey) return;
    const { row, column } = editor.getState().selection;
    switch (e.key) {
      case "ArrowUp":
        select({ row: row - 1, column });
        break;
      case "ArrowDown":
        select({ row: row + 1, column });
        break;
      case "ArrowLeft":
        select({ row, column: column - 1 });
        break;
      case "ArrowRight":
        select({ row, column: column + 1 });
        break;
      case "Enter":
      case "F2":
        beginEdit();
        break;
      default:
        if (e.key.length !== 1) return;
        beginEdit(e.key);
    }
    e.preventDefault();
  };
  let previous: ReturnType<Editor["getState"]> | undefined;
  function render() {
    const state = editor.getState();
    if (previous?.data !== state.data) {
      for (let row = 0; row < rows; row++) {
        for (let column = 0; column < columns; column++) {
          const td = cellAt({ row, column });
          const value = readCell(state, { row, column });
          if (!td.childElementCount && td.textContent !== value)
            td.textContent = value;
        }
      }
    }
    if (previous?.selection !== state.selection) {
      const focused = grid.contains(doc.activeElement);
      cancelEdit?.();
      if (previous) {
        const old = cellAt(previous.selection);
        old.tabIndex = -1;
        old.removeAttribute("aria-selected");
      }
      const active = cellAt(state.selection);
      active.tabIndex = 0;
      active.setAttribute("aria-selected", "true");
      if (focused) active.focus();
    }
    previous = state;
  }
  host.append(grid);
  render();
  const unsubscribe = editor.subscribe(render);
  return () => {
    unsubscribe();
    cancelEdit?.();
    grid.remove();
  };
}
