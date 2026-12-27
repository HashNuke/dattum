# Embed a worksheet

Choose **Embedding** in the playground to switch between plain JavaScript, composed React and prebuilt React. Enter `!` to see validation, correct the draft and press Enter. Enable **Restock command** to add an application action to the Home ribbon. Remount to keep the document and start a fresh view. Switch document to replace both.

## Packages

Use matching builds of `@dattum/core` and `@dattum/dom`. Import `@dattum/dom/style.css` once. For React, also install `@dattum/react`, React and matching React DOM. Use one copy of core across the app so command objects retain identity. Use matching versions of these ESM packages. The [standalone formula engine](formulas.md#calculate-without-the-editor) is installed automatically as a dependency of core. See [release checks](../development/release-checks.md) for evidence and setup.

## Start with React

Create the editor once per document. The application owns the editor. The prebuilt sheet manages its presenter, menus, Home ribbon and in-cell editing.

```tsx
import { useState } from "react";
import { createSpreadsheet, createWorkbook } from "@dattum/core";
import { WorkbookSheet } from "@dattum/react";
import "@dattum/dom/style.css";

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
} from "@dattum/core";
import { mountWorksheet } from "@dattum/dom";
import "@dattum/dom/style.css";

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

## Make the address editable

Use the optional name box on a worksheet with a presenter. Include the
stylesheet once. The binding takes over the address label while the
worksheet continues to own the formula input.

```js
import { bindNameBox } from "@dattum/dom";
import "@dattum/dom/name-box.css";

function addressView(root, presenter) {
  const label = root.querySelector(".dattum-value-bar strong");
  const box = bindNameBox(label, presenter);
  return () => box.dispose();
}
```

Pass `view: addressView` to `mountWorksheet` in the previous example or
`view={addressView}` to React's `WorksheetGrid`. Use a stable function in React.
If the host already supplies a view callback, call both bindings there and
run both cleanups. Unmount before disposing the presenter.

For a virtual worksheet, pass a third argument to `bindNameBox` with
`beforeSwitch(outgoingId)` to save the outgoing scroll position and
`onNavigate(snapshot)` to mount and focus `snapshot.extent`. Recheck that
the snapshot is current before deferring focus to a later render.
`onCancel()` can restore keyboard focus without scrolling. If a background
file open can replace the active document, supply `hold()`. Return a
function that releases the hold on blur or disposal.

### Navigate without a browser

```js
import { resolveDestination, selectionAddress } from "@dattum/core";

function jump(presenter, text) {
  const before = presenter.getSnapshot();
  const destination = resolveDestination(before, text);
  if (destination.kind === "unknown") return;
  const landed = presenter.navigate(before, destination);
  if (landed) return selectionAddress(landed);
}
```

`resolveDestination` throws a `RangeError` on malformed or out-of-bounds
addresses. A valid identifier without a binding returns `unknown`.
`presenter.navigate` checks the sheet, both endpoints, the exact snapshot and
the edit mode before publishing once. It throws on a stale or invalid request.
If a subscriber has already moved elsewhere, it returns `undefined`.

For a custom address field, `createNameBox(presenter)` from `@dattum/core`
owns the text and validation errors separately from cell edits. Call
`input(text)`, `submit()` or `cancel()` and then `read()`. Read again on
presenter updates. Use the returned landing only while it is current.
Call `dispose()` on removal. See [accepted addresses](spreadsheet.md#jump-with-the-name-box).

## Add sheet controls

Give the grid and the strip the same presenter. In a new workbook, request
`sheets: true` to allow creation. Share the resulting command between the
plus button and the Insert menu. This example expects separate elements
with IDs `grid` and `tabs`.

```js
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  sheetCommand,
} from "@dattum/core";
import { bindSheetStrip, mountWorksheet } from "@dattum/dom";
import "@dattum/dom/style.css";
import "@dattum/dom/sheets.css";

const { editor, entry, sheets } = createAuthoredWorkbook({
  source: "new",
  workbook: createWorkbook([{ id: "sales", name: "Sales" }]),
  sheets: true,
});
const presenter = createWorkbookPresenter(editor, { entry });
const add = sheetCommand(sheets, presenter);
const menus = {
  bar: [{ label: "Insert", items: [add.id] }],
  commands: [add],
};
const unmount = mountWorksheet(document.getElementById("grid"), {
  presenter,
  rows: 12,
  columns: 8,
  menus,
});
const strip = bindSheetStrip(document.getElementById("tabs"), presenter, {
  add,
});

function closeWorkbook() {
  strip.dispose();
  unmount();
  presenter.dispose();
}
```

In React, render `SheetStrip` next to `WorksheetGrid` from `@dattum/react`.
Pass both the same `presenter`. Supply `menus`, `rows={12}` and `columns={8}`
to the grid. Give `SheetStrip`
a stable `options` object such as `useMemo(() => ({ add }), [add])`, with
the command created once per presenter. Replacing the options dismisses the
picker. Unmount both components before disposing of the presenter.

Omit the creation command for viewers and imports. The strip still offers
search and navigation. Use `unavailable` to explain a disabled plus button.
During host-owned reviews, pass a synchronous guard as the third argument
to `sheetCommand` that reads the current state on every call, for example
`() => store.getSnapshot().reviewPending`. Call `strip.refresh()` when
that state changes, or rerender the React component. If using React state
directly, recreate the command and its options whenever the flag changes.

Headless clients can call `sheets.add(editor.getChangeRevision())` to get
`{ sheetId, revision }` without changing the active sheet. A stale revision,
failed validation or a 129th sheet throws. Use the ID for navigation.
Undo and redo preserve it, while a new addition after undo can reuse the
display name with a different ID. Each presenter remembers its own selection.

### Keep hidden sheets in the workbook

The worksheet visibility examples use matching builds from this checkout. The published 0.0.1 packages predate `visibleSheets` and the Hide and Show actions.

Use `visibleSheets` to choose which tabs to offer. Keep the complete ordered workbook when storing or restoring a document.

```ts
import { createWorkbook, visibleSheets } from "@dattum/core";

const book = createWorkbook([
  { id: "rates", name: "Rates", visibility: "hidden" },
  { id: "orders", name: "Orders" },
  { id: "internal", name: "Internal", visibility: "veryHidden" },
]);

const tabs = visibleSheets(book); // Orders
const snapshot = structuredClone(book); // All three sheets
```

The presenter starts on Orders. The DOM and React sheet strips and their pickers show only Orders. Entering `Orders!C2` in the name box jumps to C2. Entering `Rates!C2` reports an unavailable sheet and keeps the previous selection. A direct `presenter.activate("rates")` throws before discarding a draft.

Omitting `visibility` and setting it to `"visible"` have the same effect. Core omits the default in snapshots. A workbook needs at least one visible sheet. Retain the exact hidden states in storage, including `veryHidden`, which excludes a sheet from ordinary unhide controls. Use compatible readers for every saved snapshot. Older readers could discard the state.

Hidden worksheets are readable by the host. A visible formula can reveal a hidden sheet's name and values. Apply separate access controls before sharing a workbook. Version 1 collaboration requires every sheet to be visible. For a newly authored workbook you can [export hidden sheets after confirmation](workbooks.md#export-hidden-worksheets-from-a-new-workbook). Files opened with hidden worksheets still require the original download, even after Show.

### Hide or show a worksheet

For a workbook you create, opt into `visibility: true`. The option is independent of adding worksheets and trusted formula entry. With the three-sheet example above you can reveal Rates and hide Orders.

```ts
import { createAuthoredWorkbook, createWorkbookPresenter } from "@dattum/core";

const { editor, visibility } = createAuthoredWorkbook({
  source: "new",
  workbook: book,
  visibility: true,
});
const view = createWorkbookPresenter(editor);
const state = visibility.getSnapshot();
const rates = visibility.listHidden("rates")[0];
if (state.canShow && rates) {
  const receipt = visibility.show(state.revision, rates.id);
  // Orders remains selected. Hide it to move this view to Rates.
  visibility.hide(receipt.revision, "orders");
}
view.dispose();
```

Offer the results of `listHidden(query)` only when someone asks to see hidden sheets. The list excludes `veryHidden` worksheets. Show restores the tab at its original position. Hide moves each affected view to the previous visible tab or the first following one. A later visit restores each view’s selection. Undo and redo apply across views.

Keep the revision from when the user chose the action. If another edit or a host rule prevents the change, leave the original selection alone and show the error. A `SheetVisibilityError` gives a recovery code. For `pending`, finish the draft, address or paste review in the affected view. For `last-visible`, show or add another sheet. For `stale` or `unavailable`, refresh the choices. Do not retry automatically.

Keep the original actions with their editor. After a successful change, read the current revision again before any automatic navigation. Another subscriber may already have edited the workbook. Use the same editor for all its presenters. If an adapter caches the workbook, forward a stable editor method such as `getChangeRevision` or `subscribeChanges` unchanged so the views can coordinate pending edits.

### Connect a View menu and sheet strip

Give each presenter its own commands, even when two views share an editor.
Pass the same pair to that view's menu and strip. This example expects the
presenter your grid already uses and the actions returned by the editor's
factory. A file session with only Show omits the Hide command automatically.

```ts
import {
  sheetVisibilityCommands,
  type SheetVisibilityActions,
  type WorkbookPresenter,
} from "@dattum/core";
import {
  bindSheetStrip,
  bindWorksheetMenus,
  chooseHiddenSheet,
} from "@dattum/dom";
import "@dattum/dom/sheets.css";
import "@dattum/dom/style.css";

export function attachSheetControls(
  presenter: WorkbookPresenter,
  actions: SheetVisibilityActions,
  grid: HTMLTableElement,
  menuHost: HTMLElement,
  stripHost: HTMLElement,
) {
  const lifetime = new AbortController();
  const visibility = sheetVisibilityCommands(actions, presenter, (search) =>
    chooseHiddenSheet(grid.ownerDocument.body, search, lifetime.signal),
  );
  const { hide, show } = visibility;
  const commands = hide ? [hide, show] : [show];
  const releaseMenu = bindWorksheetMenus(menuHost, grid, presenter, {
    bar: [{ label: "View", items: commands.map((action) => action.id) }],
    commands,
  });
  const strip = bindSheetStrip(stripHost, presenter, { visibility });
  return () => {
    lifetime.abort();
    strip.dispose();
    releaseMenu();
  };
}
```

Call the returned function when unmounting, before disposing of the presenter.
Keep an open dialog tied to its document. If an external review can block
the action, pass a fourth argument to `sheetVisibilityCommands` that reads
the current block state. Refresh the strip when the state changes.

With React, use `const options = useMemo(() => ({ visibility }), [visibility])`
and pass `options={options}` to `SheetStrip`. Create the commands once per
presenter. See [the two-view example](../../apps/playground/src/hosts/sheets.js)
for a working pairing with plain JavaScript and cleanup.

For a custom chooser, call `search(text, offset)` inside the chooser callback.
Start at zero, display each match's `label` and return the selected `id`.
When `more` is true, add `matches.length` to the offset for the next page.
Reset the offset when the query changes. Return `undefined` on cancellation.
The search expires after a decision or a change to the view or document.

### Restore a worksheet in a custom importer

For XLSX files, use [the XLSX session factory](workbooks.md#show-an-ordinarily-hidden-worksheet). If you write a file reader, check that its file format, protection settings and your application policy permit revealing hidden sheets. After those checks, call `createRestorableWorkbook({ source: "unprotected-import", workbook })` from `@dattum/core`. This is a host assertion. Core has no access to the file or its restrictions. Use it only with an ordinarily hidden worksheet to restore.

The new session has `editor` and `visibility`. Call `visibility.listHidden()` when the user requests the list, and pass the selected ID and original revision to `visibility.show`. The user can undo the change. The session provides no Hide, Add Sheet, `FormulaEntry` or automatic calculation. Hosts retain the ordinary editor API, including `editor.applyFormulas`. Keep the original data and download rules. Opening a separate restored snapshot never adds permissions to an existing editor.

## Moving from the basic grid

Existing `Spreadsheet`, `DataGrid` and `Grid` imports still work. Keep record editors when stable IDs and field keys identify writes. For a coordinate-based workbook, convert initial values to zero-based stored cells and call `createWorkbook`. Replace basic string commands with revisioned workbook edits. Replace `mountGrid` with `mountWorksheet` or use the React components above. Register validators and observe changes on the workbook editor. A fresh editor starts a new history.

The optional `@dattum/xlsx` entry handles [browser file exchange](workbooks.md). Load it before disconnecting if the host must work offline. No server, React runtime or transport is required for the plain DOM example.
