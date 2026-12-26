// @vitest-environment jsdom
import { it, expect } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import {
  cellTools,
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  readStoredCell,
} from "@dattam/core";
import { mountWorksheet, createWorksheetToolbar } from "@dattam/dom";
import { WorksheetGrid } from "@dattam/react";

function setup(mode: "react" | "dom", authorized = true) {
  const host = document.body.appendChild(document.createElement("div"));
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [{ row: 0, column: 0, value: "Tea" }],
      },
    ]),
  });
  const presenter = createWorkbookPresenter(
    editor,
    authorized ? { entry } : {},
  );
  const toolbar = createWorksheetToolbar(),
    tools = cellTools();
  const props = {
    presenter,
    rows: 4,
    columns: 4,
    menus: {
      toolbar,
      bar: [tools.group],
      ribbon: [tools.group],
      commands: tools.commands,
    },
  };
  const root = mode === "react" ? createRoot(host) : undefined;
  const off = root ? () => root.unmount() : mountWorksheet(host, props);
  if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
  const cell = host.querySelector<HTMLTableCellElement>('td[tabindex="0"]')!;
  const value = () =>
    readStoredCell(editor.getWorkbook().sheets[0], { row: 0, column: 0 });
  function key(el: HTMLElement, options: KeyboardEventInit = {}) {
    return el.dispatchEvent(
      new KeyboardEvent("keydown", {
        key: "Delete",
        cancelable: true,
        bubbles: true,
        ...options,
      }),
    );
  }
  return {
    host,
    editor,
    presenter,
    cell,
    value,
    key,
    toolbar,
    close() {
      off();
      host.remove();
      presenter.dispose();
    },
  };
}
it.each(["dom", "react"] as const)(
  "exposes cell icons in both %s layouts and clears only a focused navigating grid",
  async (mode) => {
    const { host, editor, presenter, cell, value, key, toolbar, close } =
      setup(mode);
    try {
      for (const id of ["mergeCells", "unmergeCells", "clearContents"]) {
        const button = host.querySelector<HTMLButtonElement>(
          '[data-command="' + id + '"]',
        )!;
        expect(button.querySelector("svg")).toBeTruthy();
        expect(button.ariaLabel).toBe(button.title);
      }
      expect(key(cell)).toBe(true);
      cell.focus();
      for (const options of [
        { isComposing: true },
        { ctrlKey: true },
        { metaKey: true },
        { shiftKey: true },
        { altKey: true },
      ]) {
        expect(key(cell, options)).toBe(true);
      }
      expect(value()).toBe("Tea");
      toolbar.setLayout("ribbon");
      presenter.draft("Ice");
      expect(key(cell)).toBe(true);
      const field = host.querySelector<HTMLTextAreaElement>(
        ".dattam-value-bar textarea",
      )!;
      field.focus();
      expect(key(field)).toBe(true);
      expect(presenter.getSnapshot().draft).toBe("Ice");
      presenter.cancel();
      await new Promise((resolve) => setTimeout(resolve, 0));
      cell.focus();
      expect(key(cell)).toBe(false);
      await new Promise((resolve) => setTimeout(resolve, 0));
      expect(value()).toBeUndefined();
      expect(editor.history().undo).toBe(1);
      presenter.undo();
      expect(value()).toBe("Tea");
    } finally {
      close();
    }
    expect(key(cell)).toBe(true);
  },
);
it("leaves Delete native on a presenter without authored entry", () => {
  const { cell, value, key, close } = setup("dom", false);
  try {
    cell.focus();
    expect(key(cell)).toBe(true);
    expect(value()).toBe("Tea");
  } finally {
    close();
  }
});
it.each(["nested grid", "editable cell", "text selection"])(
  "preserves native Delete on a %s",
  (kind) => {
    const { cell, value, key, close } = setup("dom");
    try {
      let target = cell;
      if (kind === "nested grid") {
        const nested = cell.appendChild(document.createElement("table"));
        target = nested.insertRow().insertCell();
        target.tabIndex = 0;
      }
      if (kind === "editable cell")
        cell.setAttribute("contenteditable", "true");
      target.focus();
      if (kind === "text selection")
        document.getSelection()!.selectAllChildren(target);
      expect(key(target)).toBe(true);
      expect(value()).toBe("Tea");
    } finally {
      document.getSelection()?.removeAllRanges();
      close();
    }
  },
);
