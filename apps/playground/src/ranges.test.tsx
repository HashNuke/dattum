// @vitest-environment jsdom
import { it, expect } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { mountWorksheet } from "@dattam/dom";
import { WorksheetGrid } from "@dattam/react";
import {
  createWorkbookPresenter,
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
      const input = host.querySelector("textarea")!;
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
