# @dattum/react

Embed an editable Dattum spreadsheet in React 18 or 19. Use the prebuilt components, or compose your own controls with a provider and hooks.

```sh
npm install @dattum/react @dattum/core @dattum/dom react react-dom
```

Use matching React and React DOM majors and keep all Dattum packages at the same version. These ESM components use the browser DOM. Import the shared CSS once in your client entry point.

## Start with an editable grid

```jsx
import { Spreadsheet } from "@dattum/react";
import "@dattum/dom/style.css";

export function ShoppingList() {
  return (
    <Spreadsheet
      initialConfig={{
        initialData: [
          ["Product", "Quantity"],
          ["Tea", "12"],
        ],
      }}
    />
  );
}
```

The basic grid initializes on mount and edits strings. To edit records by stable ID and field, use `DataGrid` with columns and rows.

## Keep a workbook across renders

```jsx
import { useState } from "react";
import { createWorkbook, createWorkbookEditor } from "@dattum/core";
import { WorkbookSheet } from "@dattum/react";
import "@dattum/dom/style.css";

export function Inventory() {
  const [editor] = useState(() =>
    createWorkbookEditor(createWorkbook([{ id: "items", name: "Inventory" }])),
  );
  return <WorkbookSheet editor={editor} rows={12} columns={8} />;
}
```

The application owns the editor. `WorkbookSheet` manages its presenter and the prebuilt controls. For a custom workbook view use `WorksheetGrid` with a presenter you own. Dispose that presenter after its last view unmounts.

For a custom basic grid, wrap `Grid` in `DattumProvider` with your editor. Descendants can use `useEditor()` and `useEditorState()` to dispatch commands and read snapshots.

## License

Apache-2.0. Copyright 2026 Akash Manohar John. See LICENSE and NOTICE.
