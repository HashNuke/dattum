# @dattum/dom

Mount a Dattum spreadsheet in a browser using plain JavaScript. The editor owns the data and the presenter owns the selection and pending edit. This package renders the worksheet and handles keyboard, pointer and clipboard events.

```sh
npm install @dattum/core @dattum/dom
```

## Mount a worksheet

Add `<div id="sheet"></div>` to your page. Run this ESM module after the container exists. Use a bundler that handles CSS imports.

```js
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
} from "@dattum/core";
import { mountWorksheet } from "@dattum/dom";
import "@dattum/dom/style.css";

const editor = createWorkbookEditor(
  createWorkbook([
    {
      id: "items",
      name: "Inventory",
      cells: [{ row: 0, column: 0, value: "Tea" }],
    },
  ]),
);
const presenter = createWorkbookPresenter(editor);
const unmount = mountWorksheet(document.getElementById("sheet"), {
  presenter,
  rows: 12,
  columns: 8,
  menus: { ribbon: true },
});

export function closeSheet() {
  unmount();
  presenter.dispose();
}
```

Double-click A1, replace Tea with Mint and press Enter. Call `closeSheet()` when removing the view. If another view still uses the presenter, dispose it only after the last view unmounts.

Use `mountGrid(container, editor)` for a basic string spreadsheet or record grid. The bounded worksheet renderer displays up to 10,000 cells. For larger sheets, project a window onto the document.

Keep all Dattum packages at the same version. Optional control styles are exported as `formula.css`, `name-box.css`, `toolbar.css`, `compact.css`, `view.css` and `sheets.css` under `@dattum/dom`.

## License

Apache-2.0. Copyright 2026 Akash Manohar John. See LICENSE, NOTICE and THIRD_PARTY_NOTICES.
