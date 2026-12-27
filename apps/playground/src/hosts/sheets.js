import { createElement, StrictMode } from "react";
import { createRoot } from "react-dom/client";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  sheetCommand,
  sheetVisibilityCommands,
} from "@dattum/core";
import { bindSheetStrip, chooseHiddenSheet } from "@dattum/dom";
import { SheetStrip } from "@dattum/react";

/**
 * Share a new document between two independent sheet strips.
 * Each host can attach its own grid to its presenter.
 * @param {HTMLElement} plain
 * @param {HTMLElement} react
 */
export function mountSheets(plain, react) {
  const { editor, entry, sheets, visibility } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ id: "s", name: "Sales" }]),
    sheets: true,
    visibility: true,
  });
  const a = createWorkbookPresenter(editor, { entry });
  const b = createWorkbookPresenter(editor, { entry });
  const lifetime = new globalThis.AbortController();
  /**
   * @param {import("@dattum/core").WorkbookPresenter} presenter
   * @param {HTMLElement} host
   */
  const options = (presenter, host) => ({
    add: sheetCommand(sheets, presenter),
    visibility: sheetVisibilityCommands(visibility, presenter, (search) =>
      chooseHiddenSheet(host.ownerDocument.body, search, lifetime.signal),
    ),
  });
  const strip = bindSheetStrip(plain, a, options(a, plain));
  const root = createRoot(react);
  root.render(
    createElement(
      StrictMode,
      null,
      createElement(SheetStrip, {
        presenter: b,
        options: options(b, react),
      }),
    ),
  );
  return () => {
    lifetime.abort();
    root.unmount();
    strip.dispose();
    a.dispose();
    b.dispose();
  };
}
