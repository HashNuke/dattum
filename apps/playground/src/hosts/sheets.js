import { createElement, StrictMode } from "react";
import { createRoot } from "react-dom/client";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  sheetCommand,
} from "@dattam/core";
import { bindSheetStrip } from "@dattam/dom";
import { SheetStrip } from "@dattam/react";

/**
 * Share a new document between two independent sheet strips.
 * Each host can attach its own grid to its presenter.
 * @param {HTMLElement} plain
 * @param {HTMLElement} react
 */
export function mountSheets(plain, react) {
  const { editor, entry, sheets } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ id: "s", name: "Sales" }]),
    sheets: true,
  });
  const a = createWorkbookPresenter(editor, { entry });
  const b = createWorkbookPresenter(editor, { entry });
  const strip = bindSheetStrip(plain, a, { add: sheetCommand(sheets, a) });
  const root = createRoot(react);
  root.render(
    createElement(
      StrictMode,
      null,
      createElement(SheetStrip, {
        presenter: b,
        options: { add: sheetCommand(sheets, b) },
      }),
    ),
  );
  return () => {
    root.unmount();
    strip.dispose();
    a.dispose();
    b.dispose();
  };
}
