// @vitest-environment jsdom
import { it, expect } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { mountWorksheet } from "@dattam/dom";
import { WorksheetGrid } from "@dattam/react";
import {
  createWorkbookPresenter,
  createAuthoredWorkbook,
  createSpreadsheet,
  createWorkbook,
} from "@dattam/core";
function key(target: Element, key: string, mods: KeyboardEventInit = {}) {
  const event = new KeyboardEvent("keydown", {
    key,
    bubbles: true,
    cancelable: true,
    ...mods,
  });
  target.dispatchEvent(event);
  return event.defaultPrevented;
}
function paste(target: Element) {
  const event = new Event("paste", { bubbles: true, cancelable: true });
  Object.defineProperty(event, "clipboardData", {
    value: { types: ["text/plain"], getData: () => "a\tb\nc\td" },
  });
  target.dispatchEvent(event);
  return event.defaultPrevented;
}
for (const hostType of ["plain", "react"])
  it(
    hostType +
      " handles clipboard and range shortcuts, leaving text editing native",
    () => {
      const host = document.createElement("div");
      document.body.append(host);
      const editor = createSpreadsheet({
        workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
      });
      const presenter = createWorkbookPresenter(editor);
      const props = { presenter, rows: 4, columns: 3 };
      const mount = () => {
        if (hostType === "plain") return mountWorksheet(host, props);
        const root = createRoot(host);
        flushSync(() => root.render(<WorksheetGrid {...props} />));
        return () => root.unmount();
      };
      const stop = mount();
      stop();
      const release = mount();
      const cell = (n: number) => host.querySelectorAll("td")[n];
      cell(4).click();
      key(cell(4), "ArrowRight", { shiftKey: true });
      key(cell(5), "ArrowDown", { shiftKey: true });
      expect(host.querySelectorAll("td[aria-selected=true]")).toHaveLength(4);
      expect(paste(cell(8))).toBe(true);
      expect(presenter.getSnapshot().paste).toHaveLength(4);
      key(cell(8), "Escape");
      expect(editor.getWorkbook().revision).toBe(0);
      paste(cell(8));
      key(cell(8), "Enter");
      expect(editor.getWorkbook().revision).toBe(1);
      expect(cell(8).textContent).toBe("d");
      key(cell(8), "z", { ctrlKey: true });
      expect(cell(8).textContent).toBe("");
      key(cell(8), "y", { ctrlKey: true });
      expect(cell(8).textContent).toBe("d");
      key(cell(8), "z", { metaKey: true });
      key(cell(8), "Z", { metaKey: true, shiftKey: true });
      expect(editor.getWorkbook().revision).toBe(5);
      cell(4).click();
      cell(8).dispatchEvent(
        new MouseEvent("click", { shiftKey: true, bubbles: true }),
      );
      expect(presenter.getSnapshot().range).toMatchObject({
        rows: 2,
        columns: 2,
      });
      key(cell(8), "Enter");
      const input = host.querySelector<HTMLTextAreaElement>("td textarea")!;
      expect(document.activeElement).toBe(input);
      for (const k of ["z", "y", "Z", "ArrowDown"])
        expect(
          key(input, k, {
            ctrlKey: k !== "ArrowDown",
            shiftKey: k === "Z" || k === "ArrowDown",
          }),
        ).toBe(false);
      expect(paste(input)).toBe(false);
      input.value = "edited";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      key(input, "Enter");
      expect(cell(4).textContent).toBe("edited");
      release();
      expect(host.childElementCount).toBe(0);
      presenter.dispose();
      host.remove();
    },
  );
it("keeps clicks stable after scrolling and detaches old controls", () => {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Inventory", cells: [{ row: 6, column: 0, value: 1 }] },
    ]),
  });
  const presenter = createWorkbookPresenter(editor);
  const release = mountWorksheet(host, { rows: 4, columns: 3, presenter });
  presenter.select({ row: 9, column: 0 });
  const cell = host.querySelector("td")!;
  cell.click();
  cell.click();
  expect(presenter.getSnapshot().selection.row).toBe(6);
  const field = host.querySelector("textarea")!;
  field.value = "bad";
  field.dispatchEvent(new Event("input"));
  host.querySelector("button")!.click();
  expect(document.activeElement).toBe(field);
  presenter.cancel();
  release();
  key(cell, "ArrowDown");
  expect(presenter.getSnapshot().selection.row).toBe(6);
  presenter.dispose();
  host.remove();
});
it.each([24, false])("keeps modified Enter out of %s", (value) => {
  const host = document.createElement("div");
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Inventory", cells: [{ row: 0, column: 0, value }] },
    ]),
  });
  const presenter = createWorkbookPresenter(editor);
  const dispose = mountWorksheet(host, { presenter, rows: 1, columns: 1 });
  try {
    const field = host.querySelector("textarea")!;
    for (const modifier of ["ctrlKey", "metaKey", "shiftKey"]) {
      expect(key(field, "Enter", { [modifier]: true })).toBe(true);
      expect(field.value).toBe(String(value));
      expect(presenter.getSnapshot().dirty).toBe(false);
    }
  } finally {
    dispose();
    presenter.dispose();
  }
});
it("copies the entire selection, leaves local text copy alone and fails closed on denial", async () => {
  const { registerCopyPolicy } = await import("@dattam/core");
  const p = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([
        {
          id: "s",
          name: "Inventory",
          cells: [
            { row: 0, column: 0, value: 0 },
            { row: 1, column: 0, value: false },
          ],
        },
      ]),
    }),
  );
  const host = document.createElement("div");
  const detach = mountWorksheet(host, { presenter: p, rows: 1, columns: 1 });
  p.extend({ row: 1, column: 0 });
  function copy(el: Element) {
    const event = new Event("copy", { cancelable: true, bubbles: true });
    const data: Record<string, string> = {};
    Object.defineProperty(event, "clipboardData", {
      value: { setData: (k: string, v: string) => (data[k] = v) },
    });
    el.dispatchEvent(event);
    return { data, prevented: event.defaultPrevented };
  }
  const td = host.querySelector("td")!;
  expect(copy(td)).toEqual({
    data: { "text/plain": "0\r\nFALSE" },
    prevented: true,
  });
  expect(copy(host.querySelector("textarea")!)).toEqual({
    data: {},
    prevented: false,
  });
  const off = registerCopyPolicy(p, () => false);
  expect(copy(td)).toEqual({ data: {}, prevented: true });
  off();
  detach();
  p.dispose();
});
it("styles blank cells and clears reused DOM nodes after navigation", () => {
  const host = document.createElement("div");
  const e = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Sales" }]),
  });
  const p = createWorkbookPresenter(e),
    stop = mountWorksheet(host, { presenter: p, rows: 1, columns: 1 });
  e.applyFormats(0, [
    {
      sheetId: "s",
      row: 0,
      column: 0,
      rows: 1,
      columns: 1,
      appearance: {
        bold: true,
        fontFamily: "Courier New",
        fontSize: 14,
        wrap: true,
        fill: "#FAFAFA",
        color: "#123456",
        align: "center",
        border: "#C0C0C0",
      },
    },
  ]);
  const td = host.querySelector("td")!;
  expect(td.style.fontWeight).toBe("700");
  expect(td.style.fontFamily).toContain("Courier New");
  expect(td.style.fontFamily).toContain("monospace");
  expect(td.style.fontSize).toBe("14pt");
  expect(td.style.whiteSpace).toBe("pre-wrap");
  expect(td.style.textAlign).toBe("center");
  expect(td.style.backgroundColor).toBe("rgb(250, 250, 250)");
  p.select({ row: 1, column: 0 });
  expect(td.style.backgroundColor).toBe("");
  expect(td.style.fontFamily).toBe("");
  expect(td.style.fontSize).toBe("");
  expect(td.style.whiteSpace).toBe("");
  stop();
  p.dispose();
});
it("renders one accessible merged cell and persistent width with reversible geometry", () => {
  const host = document.createElement("div"),
    e = createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Sales" }]),
    });
  const p = createWorkbookPresenter(e),
    stop = mountWorksheet(host, { presenter: p, rows: 3, columns: 3 });
  e.applyLayout(0, [
    { sheetId: "s", kind: "merge", row: 0, column: 0, columns: 2, rows: 2 },
    { sheetId: "s", kind: "width", column: 0, pixels: 208 },
  ]);
  const table = host.querySelector("table")!;
  expect(table.querySelectorAll("td:not([hidden])")).toHaveLength(6);
  expect(table.querySelector("td")?.colSpan).toBe(2);
  expect(table.querySelector("td")?.rowSpan).toBe(2);
  expect(table.tHead?.rows[0].cells[1].style.width).toBe("208px");
  e.undo();
  expect(table.querySelectorAll("td:not([hidden])")).toHaveLength(9);
  expect(table.querySelector("td")?.rowSpan).toBe(1);
  stop();
  p.dispose();
});
it("reveals the anchor instead of losing replacement text outside a projection", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const p = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  const off = mountWorksheet(host, { rows: 2, columns: 2, presenter: p });
  try {
    p.extend({ row: 0, column: 7 });
    key(host.querySelector('td[tabindex="0"]')!, "C");
    expect(p.getSnapshot().draft).toBe("C");
    expect(document.activeElement).toBe(host.querySelector("td textarea"));
  } finally {
    off();
    p.dispose();
    host.remove();
  }
});
it("labels inferred paste types before one confirm or cancellation", () => {
  const host = document.createElement("div");
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
  });
  const presenter = createWorkbookPresenter(editor, { entry });
  const release = mountWorksheet(host, { presenter, rows: 2, columns: 4 });
  presenter.previewPaste("0.125\tTRUE\t007\t=1+2");
  const review = host.querySelector('[role="status"]')!;
  expect(review.textContent).toContain("number 0.125");
  expect(review.textContent).toContain("boolean true");
  expect(review.textContent).toContain('text "007"');
  expect(review.textContent).toContain('text "=1+2"');
  presenter.cancel();
  expect(review.textContent).toBe("");
  release();
  presenter.dispose();
});

it.each(["plain", "react"])(
  "%s row headers track the current window and share navigation with the column shortcut",
  (kind) => {
    const host = document.createElement("div");
    document.body.append(host);
    const editor = createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
    });
    const presenter = createWorkbookPresenter(editor);
    const props = { presenter, rows: 4, columns: 3 };
    const root = kind === "react" ? createRoot(host) : undefined;
    if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
    const unmount = root ? () => root.unmount() : mountWorksheet(host, props);
    const active = () =>
      host.querySelector<HTMLTableCellElement>('td[tabindex="0"]')!;
    const heading = (n: number) =>
      host.querySelector<HTMLTableCellElement>(
        'tbody th[aria-label="' + n + '"]',
      )!;
    const address = () =>
      host.querySelector(".dattam-value-bar strong")!.textContent;
    try {
      presenter.select({ row: 99999, column: 19 });
      expect(heading(100000).scope).toBe("row");
      expect(heading(100000).title).toMatch(/Shift\+Space/);
      heading(100000).click();
      expect(address()).toBe("100000:100000");
      expect(heading(100000).getAttribute("aria-selected")).toBe("true");
      expect(document.activeElement).toBe(active());
      expect(host.querySelectorAll('td[aria-selected="true"]')).toHaveLength(3);
      const handle =
        heading(99999).querySelector<HTMLElement>('[role="separator"]')!;
      handle.click();
      expect(address()).toBe("100000:100000");
      heading(99998).dispatchEvent(
        new MouseEvent("click", { bubbles: true, shiftKey: true }),
      );
      expect(address()).toBe("99998:100000");
      expect(host.querySelectorAll('th[aria-selected="true"]')).toHaveLength(3);
      key(active(), "ArrowUp", { shiftKey: true });
      expect(address()).toBe("99997:100000");
      key(active(), "Escape");
      expect(address()).toBe("T100000");
      expect(key(active(), " ", { shiftKey: true, ctrlKey: true })).toBe(false);
      expect(key(active(), " ", { shiftKey: true, isComposing: true })).toBe(
        false,
      );
      expect(address()).toBe("T100000");
      expect(key(active(), " ", { shiftKey: true })).toBe(true);
      expect(address()).toBe("100000:100000");
      expect(host.querySelector(".dattam-editor")).toBeNull();
      key(active(), " ", { ctrlKey: true });
      expect(address()).toBe("T:T");
      expect(
        host.querySelectorAll('tbody th[aria-selected="true"]'),
      ).toHaveLength(0);
      key(active(), "Escape");
      key(active(), "F2");
      const inline = host.querySelector(".dattam-editor")!;
      expect(key(inline, " ", { shiftKey: true })).toBe(false);
      expect(
        key(host.querySelector(".dattam-value-bar textarea")!, " ", {
          shiftKey: true,
        }),
      ).toBe(false);
      expect(presenter.getSnapshot().mode).toBe("edit");
      const remove = editor.registerValidator(() => [
        { code: "stop", field: "value", message: "Try again" },
      ]);
      presenter.draft("proposed");
      heading(99998).click();
      expect(presenter.getSnapshot().mode).toBe("edit");
      expect(document.activeElement).toBe(inline);
      remove();
      heading(99998).click();
      expect(address()).toBe("99998:99998");
      expect(editor.getChangeRevision()).toBe(1);
      key(active(), "Escape");
      paste(active());
      heading(99997).click();
      expect(presenter.getSnapshot().mode).toBe("review");
      expect(presenter.getSnapshot().wholeRows).toBe(false);
      key(active(), "Escape");
      presenter.select({ row: 1048575, column: 16383 });
      expect(key(active(), " ", { shiftKey: true })).toBe(true);
      expect(address()).toBe("1048576:1048576");
      expect(heading(1048576).getAttribute("aria-selected")).toBe("true");
      expect(host.querySelectorAll("td")).toHaveLength(12);
    } finally {
      unmount();
      presenter.dispose();
      host.remove();
    }
  },
);
it.each(["switch", "unmount"])(
  "ignores a heading click if a commit subscriber can %s the worksheet",
  (action) => {
    const host = document.createElement("div");
    document.body.append(host);
    const editor = createSpreadsheet({
      workbook: createWorkbook([
        { id: "s", name: "Inventory" },
        { id: "other", name: "Stock" },
      ]),
    });
    const p = createWorkbookPresenter(editor);
    const unmount = mountWorksheet(host, { presenter: p, rows: 8, columns: 5 });
    p.select({ row: 6, column: 2 });
    p.draft("new entry");
    const remove = p.subscribe(() => {
      if (p.getSnapshot().revision !== 1) return;
      remove();
      if (action === "switch") p.activate("other");
      else {
        unmount();
        p.dispose();
      }
    });
    const errors: ErrorEvent[] = [];
    const report = (e: ErrorEvent) => {
      errors.push(e);
      e.preventDefault();
    };
    window.addEventListener("error", report);
    try {
      host.querySelector<HTMLElement>('tbody th[aria-label="6"]')!.click();
      expect(editor.getChangeRevision()).toBe(1);
      expect(errors.map((e) => e.message)).toEqual([]);
      if (action === "switch")
        expect(p.getSnapshot()).toMatchObject({
          sheetId: "other",
          wholeRows: false,
          selection: { row: 0, column: 0 },
        });
      else expect(host.firstChild).toBeNull();
    } finally {
      window.removeEventListener("error", report);
      if (action === "switch") {
        unmount();
        p.dispose();
      }
      host.remove();
    }
  },
);
