# Embed a worksheet

Choose **Embedding** in the playground to switch between plain JavaScript, composed React and prebuilt React. Enter `!` to see validation, correct the draft and press Enter. Enable **Restock command** to add an application action to the Home ribbon. Remount to keep the document and start a fresh view. Switch document to replace both.

## Packages

Use matching builds of `@dattam/core` and `@dattam/dom`. Import `@dattam/dom/style.css` once. For React, also install `@dattam/react`, React and matching React DOM. Use one copy of core across the app so command objects retain identity. These ESM packages are verified from local tarballs. See [release checks](../development/release-checks.md) for evidence and setup.

## Start with React

Create the editor once per document. The application owns the editor. The prebuilt sheet manages its presenter, menus, Home ribbon and in-cell editing.

```tsx
import { useState } from "react";
import { createSpreadsheet, createWorkbook } from "@dattam/core";
import { WorkbookSheet } from "@dattam/react";
import "@dattam/dom/style.css";

export function Inventory() {
  const [editor] = useState(() =>
    createSpreadsheet({
      workbook: createWorkbook([{ id: "items", name: "Inventory" }]),
    }),
  );
  return <WorkbookSheet editor={editor} rows={12} columns={8} />;
}
```

Set `menus={false}` to hide the menu surfaces or pass a [menu configuration](worksheet-menus.md). The component displays a bounded region of up to 10,000 cells. Committed edits live in the editor. Replacing the editor, unmounting or hiding the prebuilt view through a React boundary that disconnects layout effects resets its selection and pending draft.

To control the view lifetime, use `createWorkbookPresenter(editor)` and pass the result to `WorksheetGrid`. Dispose the presenter after its last view unmounts. Create subscriptions during an effect or in host code outside React rendering.

The dedicated `createWorkbookEditor(workbook)` entry point opens the same
revisioned document as `createSpreadsheet({ workbook })`. It lets bundlers
omit the standalone text-grid constructor from workbook-only applications.
Use either name in JavaScript and React. Validation, sparse editing, table
operations, formula APIs and history work identically.

## Start with plain JavaScript

Provide a container such as `<div id="sheet"></div>`.

```js
import {
  createWorkbookEditor,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattam/core";
import { mountWorksheet } from "@dattam/dom";
import "@dattam/dom/style.css";

const editor = createWorkbookEditor(
  createWorkbook([{ id: "items", name: "Inventory" }]),
);
const presenter = createWorkbookPresenter(editor);
const unmount = mountWorksheet(document.getElementById("sheet"), {
  presenter,
  rows: 12,
  columns: 8,
  menus: { ribbon: true },
});

function closeSheet() {
  unmount();
  presenter.dispose();
}
```

## Moving from the basic grid

Existing `Spreadsheet`, `DataGrid` and `Grid` imports still work. Keep record editors when stable IDs and field keys identify writes. For a coordinate-based workbook, convert initial values to zero-based stored cells and call `createWorkbook`. Replace basic string commands with revisioned workbook edits. Replace `mountGrid` with `mountWorksheet` or use the React components above. Register validators and observe changes on the workbook editor. A fresh editor starts a new history.

The optional `@dattam/xlsx` entry handles [browser file exchange](workbooks.md). Load it before disconnecting if the host must work offline. No server, React runtime or transport is required for the plain DOM example.
