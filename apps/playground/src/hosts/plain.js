import { createWorkbookPresenter } from "@dattum/core";
import { mountWorksheet } from "@dattum/dom";

/**
 * @param {HTMLElement} host
 * @param {import("@dattum/core").WorkbookEditor} editor
 * @param {import("@dattum/core").WorksheetMenuConfig} menus
 */
export function mount(host, editor, menus) {
  const presenter = createWorkbookPresenter(editor);
  const unmount = mountWorksheet(host, {
    presenter,
    rows: 6,
    columns: 5,
    menus,
  });
  return () => {
    unmount();
    presenter.dispose();
  };
}
