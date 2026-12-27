import { createElement, StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { WorkbookSheet } from "@dattum/react";

/**
 * @param {HTMLElement} host
 * @param {import("@dattum/core").WorkbookEditor} editor
 * @param {import("@dattum/core").WorksheetMenuConfig} menus
 */
export function mount(host, editor, menus) {
  const root = createRoot(host);
  root.render(
    createElement(
      StrictMode,
      null,
      createElement(WorkbookSheet, { editor, rows: 6, columns: 5, menus }),
    ),
  );
  return () => root.unmount();
}
