import { createWorkbookPresenter } from "@dattam/core";
import { mountWorksheet } from "@dattam/dom";

/**
 * @param {HTMLElement} host
 * @param {import("@dattam/core").WorkbookEditor} editor
 * @param {import("@dattam/core").WorksheetMenuConfig} menus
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
