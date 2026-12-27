import { createElement, StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { createWorkbookPresenter } from "@dattum/core";
import { WorksheetGrid } from "@dattum/react";

/**
 * @param {HTMLElement} host
 * @param {import("@dattum/core").WorkbookEditor} editor
 * @param {import("@dattum/core").WorksheetMenuConfig} menus
 */
export function mount(host, editor, menus) {
  const presenter = createWorkbookPresenter(editor);
  const root = createRoot(host);
  root.render(
    createElement(
      StrictMode,
      null,
      createElement(WorksheetGrid, { presenter, rows: 6, columns: 5, menus }),
    ),
  );
  return () => {
    root.unmount();
    presenter.dispose();
  };
}
