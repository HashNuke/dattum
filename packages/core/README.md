# @dattum/core

Build an editable spreadsheet or a record grid in JavaScript or TypeScript. The headless editor owns documents, validation, undo and redo. Use it in Node or the browser without React or a server.

```sh
npm install @dattum/core
```

## Edit a workbook

Coordinates start at zero. A stored formula is an object containing its source without the leading equals sign. Strings remain literal.

```js
import {
  createCalculation,
  createWorkbook,
  createWorkbookEditor,
} from "@dattum/core";

const editor = createWorkbookEditor(
  createWorkbook([
    {
      id: "stock",
      name: "Stock",
      cells: [
        { row: 0, column: 0, value: 3 },
        { row: 0, column: 1, value: { formula: "A1*2" } },
      ],
    },
  ]),
);
const calculation = createCalculation(editor);
const input = { sheetId: "stock", row: 0, column: 0 };
const result = { ...input, column: 1 };
try {
  console.log(calculation.read(result)); // 6
  editor.apply(editor.getWorkbook().revision, [{ ...input, value: 5 }]);
  console.log(calculation.read(result)); // 10
  editor.undo();
  console.log(calculation.read(result)); // 6
} finally {
  calculation.dispose();
}
```

## Read a workbook from a worker

Use a checkout build or a release containing `restoreWorkbook` and `visibleSheets`. Both are absent from 0.0.1.

Call `restoreWorkbook` on a workbook snapshot received through structured clone. It validates the document and returns an immutable snapshot, keeping the original revisions and stored formula results. It can throw for invalid input. No editor or subscription is required.

```js
import { restoreWorkbook, visibleSheets } from "@dattum/core";

export function tabNames(snapshot) {
  const book = restoreWorkbook(snapshot);
  return visibleSheets(book).map((sheet) => sheet.name);
}
```

The snapshot includes hidden sheet data. Decide which readers may receive the complete workbook before sending it to a worker.

## Choose a host

- Use `createSpreadsheet({ initialData: [["Tea", "12"]] })` for a simple string grid. Use `createDataGrid` for records with stable IDs and named fields, even after sorting.
- Use `createWorkbookPresenter(editor)` for a custom worksheet view. Dispose the presenter after unmounting its views.
- Add `@dattum/dom` for plain JavaScript or `@dattum/react` for React components. Import `@dattum/dom/style.css` once in your browser app.
- Use `@dattum/formulas` alone for formula calculations on your own data. Use `@dattum/xlsx` for the supported subset of workbook file operations.

Keep all Dattum packages at the same version and share a single copy of core. Command tokens use object identity. These are ESM packages with TypeScript declarations.

## License

Apache-2.0. Copyright 2026 Akash Manohar John. See LICENSE and NOTICE.
