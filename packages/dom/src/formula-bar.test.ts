// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  readStoredCell,
} from "@dattum/core";
import { mountWorksheet } from "./worksheet.js";
import { bindFormulaBar } from "./formula-bar.js";

it("keeps the native editor and selection while toggling a multiline value", () => {
  const host = document.createElement("div"),
    field = document.createElement("textarea");
  field.rows = 3;
  field.value = "One\r\nTwo\n";
  host.append(field);
  document.body.append(host);
  field.focus();
  field.setSelectionRange(1, 6, "backward");
  const binding = bindFormulaBar(field);
  const button = host.querySelector("button")!;
  expect(button.type).toBe("button");
  expect(button.getAttribute("aria-label")).toBe("Expand formula bar");
  expect(button.getAttribute("aria-expanded")).toBe("false");
  expect(field.wrap).toBe("off");
  expect(field.rows).toBe(1);
  expect(button.textContent).toContain("3 lines");
  button.click();
  expect(button.getAttribute("aria-label")).toBe("Collapse formula bar");
  expect(button.getAttribute("aria-expanded")).toBe("true");
  expect(field.rows).toBeGreaterThan(1);
  expect(field.wrap).toBe("soft");
  button.click();
  expect(document.activeElement).toBe(field);
  expect(field.value).toBe("One\nTwo\n");
  expect([
    field.selectionStart,
    field.selectionEnd,
    field.selectionDirection,
  ]).toEqual([1, 6, "backward"]);
  expect(field.rows).toBe(1);
  binding.dispose();
  expect(field.rows).toBe(3);
  expect(field.hasAttribute("wrap")).toBe(false);
  expect(host.querySelector("button")).toBeNull();
  button.click();
  expect(field.rows).toBe(3);
  host.remove();
});
it("keeps the line count current on typed and host changes including read-only fields", () => {
  const host = document.createElement("div");
  host.innerHTML =
    '<div class="dattam-formula-input"><textarea readonly wrap="hard"></textarea></div><button>Apply</button>';
  const field = host.querySelector("textarea")!;
  const bar = bindFormulaBar(field);
  const button = host.querySelector("button")!;
  expect(button.previousElementSibling).toBe(field.parentElement);
  expect(button.textContent).toBe("");
  field.value = "A\nB";
  field.dispatchEvent(new Event("input"));
  expect(button.textContent).toContain("2 lines");
  field.value = "C";
  bar.refresh();
  expect(button.textContent).toBe("");
  button.click();
  expect(field.readOnly).toBe(true);
  bar.dispose();
  bar.dispose();
  expect(field.hasAttribute("rows")).toBe(false);
  expect(field.wrap).toBe("hard");
  expect(host.querySelector("button")?.textContent).toBe("Apply");
});

it("does not rewrite a native LF field when a stored CRLF draft is republished", () => {
  const value = "First\r\nLast";
  const at = { row: 0, column: 0 };
  const editor = createWorkbookEditor(
    createWorkbook([{ id: "s", name: "Sheet", cells: [{ ...at, value }] }]),
  );
  const presenter = createWorkbookPresenter(editor);
  const host = document.body.appendChild(document.createElement("div"));
  const release = mountWorksheet(host, { presenter, rows: 4, columns: 3 });
  const field = host.querySelector<HTMLTextAreaElement>(
    ".dattam-value-bar textarea",
  )!;
  const bar = bindFormulaBar(field);
  try {
    const before = editor.getWorkbook();
    expect(field.value).toBe("First\nLast");
    const write = vi.spyOn(field, "value", "set");
    field.focus();
    field.setSelectionRange(2, 4);
    host.querySelector<HTMLButtonElement>(".dattam-bar-toggle")!.click();
    presenter.draft(value);
    expect(write).not.toHaveBeenCalled();
    expect([field.selectionStart, field.selectionEnd]).toEqual([2, 4]);
    presenter.cancel();
    expect(presenter.commit()).toBe(true);
    expect(editor.getWorkbook()).toBe(before);
    expect(readStoredCell(before.sheets[0], at)).toBe(value);
    expect(editor.history()).toMatchObject({ undo: 0, redo: 0 });
  } finally {
    bar.dispose();
    release();
    presenter.dispose();
    host.remove();
  }
});

it("avoids repeated DOM updates for identical snapshots and ignores cleanup after rebinding", () => {
  const host = document.createElement("div");
  const field = host.appendChild(document.createElement("textarea"));
  field.value = "one\ntwo";
  const first = bindFormulaBar(field);
  const observer = new MutationObserver(() => {});
  observer.observe(host, { attributes: true, childList: true, subtree: true });
  first.refresh();
  expect(observer.takeRecords()).toHaveLength(0);
  observer.disconnect();
  first.dispose();
  const next = bindFormulaBar(field);
  host.querySelector("button")!.click();
  first.dispose();
  expect(field.rows).toBe(4);
  next.dispose();
});
