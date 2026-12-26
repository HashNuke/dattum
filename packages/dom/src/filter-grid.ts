import {
  filterOperand,
  type FilterView,
  type ColumnFilter,
  type Cell,
} from "@dattam/core";
import { sizeTable } from "./resize.js";
import { bindRangeDrag } from "./drag.js";
import { handleLineBreak } from "./newline.js";

/** Mount a bounded region with header filters, native copy and a shared sidebar.
 * The caller owns the view. Finish an edit with Enter or cancel with Escape.
 */
export function mountFilterGrid(host: HTMLElement, p: FilterView) {
  const doc = host.ownerDocument;
  function el<K extends keyof HTMLElementTagNameMap>(tag: K, text = "") {
    const node = doc.createElement(tag);
    node.textContent = text;
    return node;
  }
  const root = el("div"),
    bar = el("div"),
    count = el("span"),
    area = el("div"),
    viewport = el("div"),
    grid = el("table"),
    side = el("form"),
    alert = el("div");
  root.className = "dattam-filter";
  area.className = "dattam-filter-area";
  viewport.className = "dattam-viewport";
  grid.className = "dattam";
  grid.setAttribute("role", "grid");
  grid.setAttribute("aria-label", "Filtered records");
  alert.setAttribute("role", "alert");
  side.hidden = true;
  side.setAttribute("aria-label", "Filters");
  root.append(bar, alert, area);
  area.append(viewport, side);
  viewport.append(grid);
  host.append(root);
  function attempt(fn: () => void) {
    alert.textContent = "";
    try {
      fn();
    } catch (e) {
      alert.textContent = e instanceof Error ? e.message : "Update failed";
    }
  }
  function button(name: string, fn: () => void) {
    const b = el("button", name);
    b.type = "button";
    b.onclick = () => attempt(fn);
    return b;
  }
  const { fields } = p.getSnapshot();
  const sizing = sizeTable(grid, p);
  const head = grid.createTHead().insertRow();
  head.append(el("th", "#"));
  const body = grid.createTBody();
  let opener: HTMLButtonElement | undefined;
  function close() {
    side.hidden = true;
    opener?.setAttribute("aria-expanded", "false");
    opener?.focus();
    alert.textContent = "";
  }
  const field = el("select"),
    op = el("select"),
    value = el("input"),
    apply = el("button", "Apply filter"),
    rules = el("div");
  apply.type = "submit";
  field.setAttribute("aria-label", "Filter field");
  op.setAttribute("aria-label", "Condition");
  value.setAttribute("aria-label", "Filter value");
  value.placeholder = "Value";
  for (const { field: name } of fields) {
    const option = el("option", name);
    option.value = name;
    field.append(option);
  }
  side.append(
    button("Close", close),
    el("strong", "Filters"),
    rules,
    field,
    op,
    value,
    apply,
  );
  function load() {
    const { type } = fields[field.selectedIndex];
    const existing = p
      .getSnapshot()
      .filters.find((f) => f.field === field.value);
    op.replaceChildren();
    for (const [id, title] of Object.entries({
      equals: "Equals",
      ...(type === "number"
        ? { gt: "Greater than", lt: "Less than" }
        : type === "text"
          ? { contains: "Contains" }
          : {}),
      blank: "Is blank",
    })) {
      const choice = el("option", title);
      choice.value = id;
      op.append(choice);
    }
    op.value = existing?.op ?? "equals";
    value.value =
      existing && existing.op !== "blank" ? String(existing.value) : "";
    value.hidden = op.value === "blank";
  }
  field.onchange = load;
  op.onchange = () => {
    value.hidden = op.value === "blank";
  };
  side.onkeydown = (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      close();
    }
  };
  side.onsubmit = (e) => {
    e.preventDefault();
    attempt(() => {
      const name = field.value,
        kind = op.value;
      const operand =
        kind === "blank"
          ? undefined
          : filterOperand(fields[field.selectedIndex].type, value.value);
      p.filter({ field: name, op: kind, value: operand } as ColumnFilter);
    });
  };
  function open(i: number, from?: HTMLButtonElement) {
    if (p.getSnapshot().editing) throw Error("Finish the edit first");
    opener?.setAttribute("aria-expanded", "false");
    opener = from ?? headers[i].filter;
    opener.setAttribute("aria-expanded", "true");
    side.hidden = false;
    field.selectedIndex = i;
    load();
    field.focus();
  }
  const headers = fields.map(({ field: name }, i) => {
    const th = el("th"),
      sort = button(name, () => p.sort(name)),
      filter = button("▽", () => open(i));
    filter.setAttribute("aria-label", "Filter " + name);
    filter.setAttribute("aria-expanded", "false");
    sort.setAttribute("aria-label", "Sort " + name);
    th.append(sort, filter);
    head.append(th);
    return { th, filter, sort };
  });
  const clear = button("Clear filters", () => {
    p.clear();
    load();
  });
  const toggle: HTMLButtonElement = button("Filters", () => open(0, toggle));
  toggle.setAttribute("aria-expanded", "false");
  bar.append(toggle, clear, count);
  const focus = () =>
    (body.querySelector<HTMLElement>('td[tabindex="0"]') ?? toggle).focus();
  const locate = (td: HTMLTableCellElement) => ({
    row: Number(td.dataset.row),
    column: td.cellIndex - 1,
  });
  let offset = 0;
  const page = 32;
  function render() {
    const { rows, total, filters, band, editing, sort } = p.getSnapshot();
    if (editing) return;
    count.textContent =
      rows.length +
      " of " +
      total +
      " rows" +
      (!rows.length ? " · No matches" : "");
    clear.disabled = !filters.length;
    headers.forEach(({ th, filter }, i) => {
      const name = fields[i].field;
      filter.setAttribute(
        "aria-pressed",
        String(filters.some((c) => c.field === name)),
      );
      th.setAttribute(
        "aria-sort",
        sort?.field === name
          ? sort.descending
            ? "descending"
            : "ascending"
          : "none",
      );
    });
    rules.replaceChildren(
      ...filters.map((c) =>
        button(
          "Remove " +
            c.field +
            " " +
            c.op +
            (c.op === "blank" ? "" : " " + c.value),
          () => {
            p.clear(c.field);
            load();
            field.focus();
          },
        ),
      ),
    );
    const active = band?.extent;
    if (!active) offset = 0;
    else
      offset = Math.max(
        0,
        Math.min(
          active.row,
          Math.max(offset, active.row - page + 1),
          Math.max(0, rows.length - page),
        ),
      );
    const restore = body.contains(doc.activeElement);
    while (body.rows.length > Math.min(page, rows.length - offset))
      body.deleteRow(-1);
    rows.slice(offset, offset + page).forEach((r, j) => {
      const tr = body.rows[j] ?? body.insertRow();
      if (!tr.cells.length) tr.append(el("th"));
      tr.cells[0].textContent = r.id;
      fields.forEach((_, column) => {
        const v = r.values[column];
        const td = tr.cells[column + 1] ?? tr.insertCell();
        const row = j + offset;
        td.dataset.row = String(row);
        td.textContent = String(v ?? "");
        const edges = band?.edges({ row, column });
        if (edges !== undefined) td.dataset.edges = edges;
        else delete td.dataset.edges;
        td.setAttribute("aria-selected", String(edges !== undefined));
        td.tabIndex = active?.row === row && active.column === column ? 0 : -1;
      });
    });
    sizing.render(
      "filters",
      (i) => rows[i + offset].id,
      (i) => fields[i].field,
    );
    if (restore) focus();
  }
  function select(cell: Cell, extend: boolean) {
    if (p.getSnapshot().editing) return;
    p.select(cell, extend);
    focus();
  }
  const drag = bindRangeDrag(grid, locate, select);
  function edit(td: HTMLTableCellElement, initial?: string) {
    if (!p.getSnapshot().editable || p.getSnapshot().editing) return;
    const cell = locate(td);
    select(cell, false);
    if (!side.hidden) close();
    const input = el("textarea");
    input.className = "dattam-editor";
    input.setAttribute("aria-label", "Edit cell");
    input.rows = 1;
    input.value = initial ?? td.textContent ?? "";
    p.begin();
    td.replaceChildren(input);
    input.focus();
    input.onkeydown = (e) => {
      e.stopPropagation();
      if (
        e.isComposing ||
        handleLineBreak(input, e, () => {}, fields[cell.column].type === "text")
      )
        return;
      if (e.key === "Enter" || e.key === "Escape" || e.key === "Tab") {
        e.preventDefault();
        attempt(() => {
          if (e.key === "Escape") p.cancel();
          else p.commit(input.value);
          focus();
        });
      }
    };
  }
  // Keep the draft and its Enter/Escape handling reachable until resolved.
  root.addEventListener(
    "mousedown",
    (e) => {
      const input = body.querySelector("textarea");
      if (input && e.target !== input) {
        e.preventDefault();
        input.focus();
      }
    },
    true,
  );
  grid.onclick = (e) => {
    const td = (e.target as HTMLElement).closest("td");
    if (td) select(locate(td), e.shiftKey);
  };
  grid.ondblclick = (e) => {
    const td = (e.target as HTMLElement).closest("td");
    if (td) edit(td);
  };
  grid.onkeydown = (e) => {
    const td = e.target as HTMLTableCellElement;
    if (td.tagName !== "TD" || p.getSnapshot().editing || e.isComposing) return;
    const { row, column } = locate(td),
      last = p.getSnapshot().rows.length - 1;
    const mod = e.ctrlKey || e.metaKey;
    const end = fields.length - 1;
    const positions: Record<string, number[]> = {
      ArrowLeft: [row, mod ? 0 : column - 1],
      ArrowRight: [row, mod ? end : column + 1],
      ArrowUp: [mod ? 0 : row - 1, column],
      ArrowDown: [mod ? last : row + 1, column],
      Home: [mod ? 0 : row, 0],
      End: [mod ? last : row, end],
      PageUp: [row - page, column],
      PageDown: [row + page, column],
    };
    const next = positions[e.key];
    if (next) {
      e.preventDefault();
      select(
        {
          row: Math.min(last, Math.max(0, next[0])),
          column: Math.min(end, Math.max(0, next[1])),
        },
        e.shiftKey,
      );
    } else if (
      !mod &&
      !e.altKey &&
      (e.key === "F2" || e.key === "Enter" || e.key.length === 1)
    ) {
      e.preventDefault();
      edit(td, e.key.length === 1 ? e.key : undefined);
    }
  };
  grid.oncopy = (e) => {
    if (!(e.target as HTMLElement).matches("td")) return;
    e.preventDefault();
    attempt(() => e.clipboardData?.setData("text/plain", p.copy()));
  };
  grid.onpaste = (e) => {
    if ((e.target as HTMLElement).matches("td")) {
      e.preventDefault();
      alert.textContent = "Open one cell to paste into a filtered view.";
    }
  };
  const off = p.subscribe(render);
  render();
  return () => {
    off();
    drag();
    sizing.dispose();
    root.remove();
    if (p.getSnapshot().editing) p.cancel();
  };
}
