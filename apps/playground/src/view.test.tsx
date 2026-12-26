// @vitest-environment jsdom
import { it, expect } from "vitest";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import {
  createWorkbookEditor,
  createWorkbook,
  createWorkbookPresenter,
  viewTools,
} from "@dattam/core";
import { mountWorksheet, bindWorksheetView } from "@dattam/dom";
import { WorksheetGrid } from "@dattam/react";

function setup() {
  const editor = createWorkbookEditor(
    createWorkbook([{ name: "Sales", id: "s" }]),
  );
  const presenter = createWorkbookPresenter(editor);
  const view = viewTools(presenter);
  const options = {
    presenter,
    rows: 4,
    columns: 5,
    menus: { bar: [view.group], commands: view.commands },
  };
  const host = document.body.appendChild(document.createElement("div"));
  return { options, host, view, presenter };
}

it.each(["dom", "react"])(
  "applies display changes to a mounted %s worksheet without replacing editors",
  (mode) => {
    const { host, view, options, presenter } = setup();
    const props = { ...options, view: bindWorksheetView };
    const root = mode === "react" ? createRoot(host) : undefined;
    const release = root
      ? () => flushSync(() => root.unmount())
      : mountWorksheet(host, props);
    if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
    try {
      const sheet = host.querySelector<HTMLElement>(".dattam-sheet")!;
      const grid = host.querySelector("table")!;
      const bar = host.querySelector("textarea")!;
      bar.focus();
      view.setFormulaBar(false);
      expect(sheet.dataset.hiddenBar).toBe("navigate");
      expect(document.activeElement).toBe(
        grid.querySelector('td[tabindex="0"]'),
      );
      expect(presenter.previewPaste("one\ttwo")).toBe(true);
      expect(sheet.dataset.hiddenBar).toBe("review");
      presenter.cancel();
      presenter.draft("pending");
      expect(sheet.dataset.hiddenBar).toBe("edit");
      presenter.cancel();
      view.setFormulaBar(true);
      expect(sheet.dataset.hiddenBar).toBeUndefined();
      host.querySelector<HTMLButtonElement>(".dattam-menubar button")!.click();
      expect(document.querySelector(".dattam-popup")).toBeTruthy();
      view.setGridlines(false);
      expect(document.querySelector(".dattam-popup")).toBeNull();
      expect(document.activeElement).toBe(
        host.querySelector(".dattam-menubar button"),
      );
      const active = grid.querySelector<HTMLElement>('td[tabindex="0"]')!;
      active.focus();
      active.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "F10",
          shiftKey: true,
          bubbles: true,
        }),
      );
      expect(document.querySelector(".dattam-popup")).toBeTruthy();
      view.setZoom(75);
      expect(document.activeElement).toBe(active);
      view.setZoom(100);
      expect(sheet.hasAttribute("data-no-gridlines")).toBe(true);
      const cell = grid.querySelector("td")!;
      cell.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
      const inline = cell.querySelector("textarea")!;
      expect(inline).toBeTruthy();
      inline.value = "Coffee";
      inline.dispatchEvent(new InputEvent("input", { bubbles: true }));
      inline.setSelectionRange(2, 4);
      view.setZoom(150);
      if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
      expect(grid.style.zoom).toBe("1.5");
      expect(document.activeElement).toBe(inline);
      expect([inline.selectionStart, inline.selectionEnd]).toEqual([2, 4]);
      expect(inline.value).toBe("Coffee");
      view.setZoom(100);
      expect(grid.style.zoom).toBe("");
      release();
      view.setZoom(75);
      expect(grid.style.zoom).toBe("");
      expect(host.childElementCount).toBe(0);
    } finally {
      host.remove();
      presenter.dispose();
    }
  },
);

it("leaves unbound hosts unchanged, and restores settings on remount", () => {
  const { options, host, view, presenter } = setup();
  view.setZoom(200);
  view.setGridlines(false);
  const release = mountWorksheet(host, options);
  expect(host.querySelector("table")!.style.zoom || "").toBe("");
  expect(host.querySelector("[data-no-gridlines]")).toBeNull();
  release();
  const stop = mountWorksheet(host, { ...options, view: bindWorksheetView });
  expect(host.querySelector("table")!.style.zoom).toBe("2");
  expect(host.querySelector("[data-no-gridlines]")).toBeTruthy();
  stop();
  presenter.dispose();
  host.remove();
});
