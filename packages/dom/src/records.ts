import { bindGridCopy } from "./copy.js";
import { sortHeader } from "./sort.js";
import { sizeTable } from "./resize.js";
import { handleLineBreak } from "./newline.js";
import { bindRangeDrag } from "./drag.js";
import type { RecordPresenter } from "@dattam/core";

/** Mount a bounded typed grid with a native editor for the active field.
 * The caller owns the presenter. Call the returned cleanup before releasing it.
 */
export function mountRecords(host: HTMLElement, p: RecordPresenter) {
  const doc = host.ownerDocument;
  const root = doc.createElement("div");
  root.className = "dattam-records";
  const bar = doc.createElement("div"),
    label = doc.createElement("label");
  const title = doc.createElement("span");
  label.append(title);
  bar.append(label);
  const events = new (doc.defaultView?.AbortController ?? AbortController)();
  const { signal } = events;
  function button(text: string, click: () => void) {
    const node = doc.createElement("button");
    node.type = "button";
    node.textContent = text;
    node.addEventListener("click", click, { signal });
    bar.append(node);
    return node;
  }
  const apply = button("Apply", () => {
    if (p.commit()) focus();
    else control?.focus();
  });
  const clear = button("Clear", () => p.clear());
  const cancel = button("Cancel", () => {
    p.cancel();
    focus();
  });
  const undo = button("Undo", p.undo),
    redo = button("Redo", p.redo);
  const error = doc.createElement("div");
  error.setAttribute("role", "alert");
  const viewport = doc.createElement("div");
  viewport.className = "dattam-viewport";
  const grid = doc.createElement("table");
  grid.className = "dattam";
  grid.setAttribute("role", "grid");
  grid.setAttribute("aria-label", "Records");
  function focus() {
    grid.querySelector<HTMLElement>("td[tabindex='0']")?.focus();
  }
  viewport.append(grid);
  root.append(bar, error, viewport);
  let control:
    HTMLSelectElement | HTMLInputElement | HTMLTextAreaElement | undefined;
  let previous: ReturnType<typeof p.getSnapshot> | undefined;
  let origin = { row: 0, column: 0 };
  const sizing = sizeTable(grid, p);
  function render() {
    const view = p.getSnapshot();
    const { target, column, state, value, draft } = view;
    const kind = column.type;
    const changed = previous?.target !== target || previous?.column !== column;
    if (changed) {
      title.textContent = column.title;
      control?.remove();
      if (kind === "singleSelect") {
        const select = doc.createElement("select");
        for (const option of [{ id: "", label: "—" }, ...column.options]) {
          const node = doc.createElement("option");
          node.value = option.id;
          node.textContent = option.label;
          node.disabled = !option.id;
          select.append(node);
        }
        control = select;
      } else if (kind === "text") {
        const text = doc.createElement("textarea");
        text.rows = 2;
        control = text;
      } else {
        const input = doc.createElement("input");
        input.type =
          kind === "boolean" ? "checkbox" : kind === "date" ? "date" : "text";
        if (kind === "number") input.inputMode = "decimal";
        control = input;
      }
      label.append(control);
    }
    if (control) {
      control.disabled = !target;
      if (kind === "boolean") {
        const checkbox = control as HTMLInputElement;
        checkbox.indeterminate = value === null;
        checkbox.checked = value === true;
      } else {
        const text = draft ?? String(value ?? "");
        if (control.value !== text) control.value = text;
      }
    }
    apply.disabled = draft === undefined;
    clear.disabled = !target;
    cancel.disabled = draft === undefined && !view.error;
    undo.disabled = !view.canUndo;
    redo.disabled = !view.canRedo;
    const issue = view.error;
    error.textContent = issue
      ? [issue.id, issue.field, issue.code, "expected " + issue.expected]
          .filter(Boolean)
          .join(" · ")
      : "";
    const repaint =
      view.format !== previous?.format ||
      view.band !== previous?.band ||
      changed ||
      state !== previous?.state;
    previous = view;
    if (!repaint) return;
    const focused = grid.contains(doc.activeElement);
    const sortFocus = focused
      ? (doc.activeElement as HTMLElement)?.dataset.sort
      : undefined;
    const projected = p.project(origin);
    origin = projected.origin;
    grid.replaceChildren();
    const head = grid.createTHead().insertRow();
    head.append(doc.createElement("th"));
    for (const c of projected.columns) {
      const th = doc.createElement("th");
      sortHeader(th, c.title, c.field, state.sort);
      head.append(th);
    }
    const body = grid.createTBody();
    for (const [i, row] of projected.rows.entries()) {
      const tr = body.insertRow(),
        th = doc.createElement("th");
      th.textContent = String(origin.row + i + 1);
      tr.append(th);
      for (const c of row.cells) {
        const td = tr.insertCell();
        td.textContent = c.text;
        td.dataset.id = row.id;
        td.dataset.field = c.field;
        if (c.edges !== undefined) td.dataset.edges = c.edges;
        td.tabIndex = c.active ? 0 : -1;
        if (c.selected) td.setAttribute("aria-selected", "true");
      }
    }
    sizing.render(
      "",
      (i) => projected.rows[i].id,
      (i) => projected.columns[i].field,
    );
    if (sortFocus)
      Array.from(head.querySelectorAll("button"))
        .find((el) => el.dataset.sort === sortFocus)
        ?.focus();
    else if (focused) focus();
  }
  bar.addEventListener(
    "input",
    (e) => {
      if (e.target !== control || !control) return;
      const { type } = p.getSnapshot().column;
      if (type === "number" || type === "text" || type === "date")
        p.input(control.value);
    },
    { signal },
  );
  bar.addEventListener(
    "change",
    (e) => {
      if (e.target !== control || !control) return;
      const { type } = p.getSnapshot().column;
      if (type === "boolean") p.choose((control as HTMLInputElement).checked);
      if (type === "singleSelect") {
        if (control.value) p.choose(control.value);
        render();
      }
    },
    { signal },
  );
  bar.addEventListener(
    "keydown",
    (e) => {
      if (e.isComposing || e.target !== control) return;
      if (e.key === "Escape") {
        e.preventDefault();
        p.cancel();
        focus();
      }
      const { column, draft } = p.getSnapshot();
      if (
        e.key === "Enter" &&
        (column.type === "number" ||
          column.type === "text" ||
          column.type === "date")
      ) {
        if (
          column.type === "text" &&
          control &&
          handleLineBreak(control as HTMLTextAreaElement, e, () =>
            p.input(control!.value),
          )
        )
          return;
        e.preventDefault();
        if (draft === undefined || p.commit()) focus();
      }
    },
    { signal },
  );
  grid.addEventListener(
    "click",
    (e) => {
      const node = e.target as HTMLElement;
      const { sort, id, field } = node.dataset;
      if (sort) p.sort(sort);
      if (id && field) {
        if (e.shiftKey) p.extend({ id, field });
        else p.select({ id, field });
        focus();
      }
    },
    { signal },
  );
  grid.addEventListener(
    "dblclick",
    (e) => {
      if ((e.target as HTMLElement).tagName === "TD") control?.focus();
    },
    { signal },
  );
  grid.addEventListener(
    "paste",
    (e) => {
      if ((e.target as HTMLElement).tagName !== "TD") return;
      if (!e.clipboardData?.types.includes("text/plain")) return;
      e.preventDefault();
      p.paste(e.clipboardData.getData("text/plain"));
    },
    { signal },
  );
  grid.addEventListener(
    "keydown",
    (e) => {
      if (e.isComposing || (e.target as HTMLElement).tagName !== "TD") return;
      const key = e.key.toLowerCase();
      if (key === "enter") {
        e.preventDefault();
        control?.focus();
        return;
      }
      if (key === "escape") p.cancel();
      else if ((e.ctrlKey || e.metaKey) && (key === "z" || key === "y")) {
        if (key === "y" || e.shiftKey) p.redo();
        else p.undo();
      } else if (key === "arrowleft") p.move(0, -1, e.shiftKey);
      else if (key === "arrowright") p.move(0, 1, e.shiftKey);
      else if (key === "arrowup") p.move(-1, 0, e.shiftKey);
      else if (key === "arrowdown") p.move(1, 0, e.shiftKey);
      else return;
      e.preventDefault();
      focus();
    },
    { signal },
  );
  host.append(root);
  render();
  const stop = p.subscribe(render);
  const releaseCopy = bindGridCopy(grid, p);
  const releaseDrag = bindRangeDrag(
    grid,
    (td) => ({ id: td.dataset.id!, field: td.dataset.field! }),
    (pos, extend) => {
      if (p.getSnapshot().draft !== undefined) return;
      if (extend) p.extend(pos);
      else p.select(pos);
      focus();
    },
    (rows, columns) => {
      if (p.getSnapshot().draft !== undefined) return false;
      const before = p.getSnapshot().band.extent;
      if (rows) p.move(rows, 0, true);
      if (columns) p.move(0, columns, true);
      const after = p.getSnapshot().band.extent;
      return before.row !== after.row || before.column !== after.column;
    },
  );
  return () => {
    sizing.dispose();
    releaseCopy();
    releaseDrag();
    events.abort();
    stop();
    root.remove();
  };
}
