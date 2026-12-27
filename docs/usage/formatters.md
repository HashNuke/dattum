# Format cells with JavaScript

In **Strict**, open **JavaScript formatters**. Choose Units, then enable
**Override p1**. Sort by Stock and switch the record host between React
and plain JavaScript. The override follows record p1. Both the numeric
value and its display text appear below the controls. Try literal markup,
a throwing function, and currency in two locales.

Attach formatters to the presenter that the view renders. No React import
is required. Here is a strict record example.

```js
import { createRecordPresenter } from "@dattum/core";
import { mountRecords } from "@dattum/dom";

const view = createRecordPresenter(grid);
const unmount = mountRecords(container, view);
view.formatters.configure("en-US", { unit: "boxes" });
const removeColumn = view.formatters.register(
  { field: "stock" },
  ({ value, context }) => (value == null ? "" : value + " " + context.unit),
);
const removeOverride = view.formatters.register(
  { field: "stock", id: "p1" },
  ({ value }) => "Reserved · " + value,
);

// At teardown
removeOverride();
removeColumn();
unmount();
view.dispose();
```

For React, pass the same presenter to `RecordGrid`, `Grid` or
`WorksheetGrid` for the corresponding kind of editor. Flexible grids
also use field and ID. A standalone spreadsheet uses zero-based
`{ column: 1 }` or `{ row: 3, column: 1 }`. Include `sheetId` for a workbook.

A cell override wins over its column default. A registration replaces any
prior registration for that target. Cleanup is idempotent and only removes
the matching callback. Changing the locale or context updates the projection.
Record sorting, validation, editing and dirty tracking still use stored
values. Displayed copy uses formatted text. Raw copy bypasses formatters.
Formula callbacks receive the cached scalar, which may be stale or missing.

Use trusted, synchronous functions. The input supplies a read-only target,
value, locale and a shallow immutable context of scalar values. Return a
string of up to 65,536 UTF-16 code units. The grid renders it as text.
An exception or invalid result falls back to the built-in display. Inspect
`view.formatters.diagnostics()` for the last twenty failure codes. Synchronous
writes to the same editor are blocked during formatting. This is not a
sandbox. Never run callbacks from imported data. JavaScript functions are
local to the view and are never exported as spreadsheet number formats.
