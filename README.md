# Dattum

Dattum is an embeddable spreadsheet editor and record grid. Use the headless engine directly or add a browser view. Workbooks can be edited locally without a backend.

## Install

Choose the packages your application imports. All five are ESM modules with TypeScript declarations and share one release version.

| Package                                         | Use it for                                                           |
| ----------------------------------------------- | -------------------------------------------------------------------- |
| [@dattum/formulas](packages/formulas/README.md) | Standalone calculation, parsing, highlighting and dependency queries |
| [@dattum/core](packages/core/README.md)         | Revisioned workbooks, record grids and presenters                    |
| [@dattum/dom](packages/dom/README.md)           | Plain JavaScript views, controls and styles                          |
| [@dattum/react](packages/react/README.md)       | React 18 or 19 components and hooks                                  |
| [@dattum/xlsx](packages/xlsx/README.md)         | Local browser workers for a subset of Strict and Transitional XLSX   |

```sh
npm install @dattum/core @dattum/dom
```

For React, install `@dattum/react` with matching versions of React and React DOM. To calculate without an editor, install only `@dattum/formulas`. See [changes by package](CHANGELOG.md), [checkout migration](docs/development/release-checks.md#migrate-a-local-checkout-from-dattam) and the [Apache-2.0 license](LICENSE).

## Run the playground

Run `npm ci` and `npm run dev` to open the React playground. Choose **Spreadsheet** for a sales workbook with live formulas and an inventory sheet. Click C2, type 4 and press Enter to see the total rise to $99.00. Use **File → New blank workbook** to start from scratch. Choose **Go to → Show steps** for an exercise. Use **File → All playgrounds** to return or **File → Developer demos** for independent examples. See the [spreadsheet guide](docs/usage/spreadsheet.md) for what carries over. Committed changes and undo history in the workspace survive these same-tab visits until reload. **Open an XLSX file** and **Data grid** start with separate copies of the same inventory. Try editing a material in the data grid, then sort by item and watch the record ID in the inspector.

For a ready-to-use worksheet with a configurable Home ribbon, start with [Embedding a worksheet](docs/usage/embedding.md). Try **Embedding** in the playground for copyable JavaScript and React examples. See [the verified feature matrix](docs/development/release-checks.md) for package versions, test coverage and limitations.

## Choosing an editor

|               | Spreadsheet                                                    | Data grid                               |
| ------------- | -------------------------------------------------------------- | --------------------------------------- |
| Source        | A matrix of initial values                                     | Records and developer-defined columns   |
| Identity      | Row and column coordinates, displayed as A1, B1, …             | Stable record ID and field key          |
| Headers       | Generated letters and numbers. The first data row is editable. | Column titles supplied by the developer |
| Write command | `SET_CELL_COMMAND` with zero-based row and column              | `SET_FIELD_COMMAND` with id and field   |

These two basic editors accept strings. For typed cells use the [workbook API](docs/usage/workbooks.md) or [strict records](docs/usage/strict-records.md). Data grid records need a unique nonempty string `id` and a string for each configured field. Sorting reorders records and preserves the selected record. The basic grid mounts every cell. For larger sheets, project bounded windows as in the XLSX playground.

## React

Import the shared CSS once. The ready-to-use components read their initial configuration on mount.

```tsx
import "@dattum/dom/style.css";
import { DataGrid, Spreadsheet } from "@dattum/react";

export function Example() {
  return (
    <>
      <Spreadsheet initialConfig={{ initialData: [["Tea", "12"]] }} />
      <DataGrid
        initialConfig={{
          columns: [{ field: "item", title: "Item" }],
          rows: [{ id: "sku-1", item: "Tea" }],
        }}
      />
    </>
  );
}
```

For custom behavior, create an editor once and render `<DattumProvider editor={editor}><Grid /></DattumProvider>`. Descendants can use `useEditor()` to dispatch commands and `useEditorState()` to subscribe to immutable snapshots. See [the playground](apps/playground/src/main.tsx) for the inspector and sort control.

## Plain JavaScript

```js
import { createSpreadsheet, SET_CELL_COMMAND } from "@dattum/core";
import { mountGrid } from "@dattum/dom";
import "@dattum/dom/style.css";

const editor = createSpreadsheet();
const unmount = mountGrid(document.querySelector("#sheet"), editor);
const unsubscribe = editor.subscribe(() => console.log(editor.getState()));
editor.dispatchCommand(SET_CELL_COMMAND, { row: 0, column: 0, value: "Tea" });

// Call unsubscribe() and unmount() when disposing of the view.
```

The core runs without a browser. Use `createCommand()` to define additional commands. Handlers registered with `editor.registerCommand()` run newest first. Return true to handle the command or false to pass it on. The registration returns a cleanup function.

## API documentation

Run `npm run docs:api` to validate the public TSDoc comments and generate the reference at `dist/api/index.html`.

## Custom views

Use `createGridPresenter(editor)` from `@dattum/core` for a browser-free view model. Read `getSnapshot()`, subscribe to updates, and send actions such as `{ type: "beginEdit" }` and `{ type: "commit" }`. Pass a host-owned presenter to `mountGrid(host, editor, presenter)` or `<Grid presenter={presenter} />` and call `presenter.dispose()` when finished. The playground's **Presenter** demo lets you sort during an edit with Alt + S and compare both views.

## License

Copyright 2026 Akash Manohar John

Licensed under the [Apache License, Version 2.0](LICENSE). See [NOTICE](NOTICE) for attribution.
