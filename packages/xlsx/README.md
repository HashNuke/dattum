# @dattum/xlsx

Read, inspect and write selected XLSX features locally in a browser. Jobs run in dedicated workers and require permission to start workers from blob URLs. The package does not upload documents or fetch external targets.

```sh
npm install @dattum/xlsx
```

## Open a file and offer a data-only copy

Pass a browser `File` from a file picker to this ESM function. It keeps the original file available and passes all blocking reasons to the writer.

```js
import { importXlsx, exportXlsx } from "@dattum/xlsx";

export async function makeCopy(file) {
  const opened = await importXlsx(await file.arrayBuffer());
  if (opened.blocked.length) {
    throw new Error(opened.blocked.join("\n"));
  }
  const message = [
    ...opened.warnings,
    "The copy drops formatting. Create a new data-only file?",
  ].join("\n");
  if (!window.confirm(message)) return;
  const bytes = await exportXlsx(opened.workbook, {
    mode: "data-only",
    dialect: opened.dialect,
    blocked: opened.blocked,
  });
  return new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
```

Handle rejections in your UI and allow the user to keep the original. Pass an `AbortSignal` as `signal` or set `timeoutMs` in the options to control a job. Import `inspectXlsx` from `@dattum/xlsx/inspect` to examine the package inventory separately. A readable inventory does not guarantee a successful import.

## File boundaries

Support covers a subset of Strict and Transitional SpreadsheetML. Data-only export omits formatting and cached formula results. Newly authored workbooks can export selected styles, merges, tables and one local sum PivotTable in formatted mode. Formula evaluation and file export have different supported subsets.

Keep the original bytes for an unchanged download. Unsupported content can produce warnings or prevent an export. Full Excel fidelity, macros and OpenDocument spreadsheets are outside this release.

## License

Apache-2.0. Copyright 2026 Akash Manohar John. See LICENSE, NOTICE and THIRD_PARTY_NOTICES.
