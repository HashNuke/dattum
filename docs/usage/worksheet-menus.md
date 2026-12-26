# Worksheet menus and in-cell editing

Open **Blank spreadsheet**. Type Tea in A1, press Tab, type 12 in B1,
then press Enter. Double-click A1 or press F2 to change the existing text.
Press Escape to discard the draft. The value bar above the sheet edits
the same draft. Selecting another cell commits a valid change.

| Action                          | Keys                                                    |
| ------------------------------- | ------------------------------------------------------- |
| Replace the current value       | Start typing in a selected cell                         |
| Edit existing text              | F2 or Enter                                             |
| Commit an in-cell edit and move | Enter moves down, Tab moves right, Shift+Tab moves left |
| Add a line to text              | Alt, Ctrl, Command or Shift with Enter                  |
| Open the menu bar from a cell   | F10, then Down                                          |
| Open the selection menu         | Shift+F10 or Context Menu                               |
| Close a menu                    | Escape                                                  |

While editing existing text, arrow keys move the caret. During typed
replacement, an unmodified arrow commits the value and moves. Scrolling
an edited cell out of an imported workbook window leaves the draft in
the value bar. Formula and error cells in imported files remain protected.
The blank worksheet accepts text in empty cells. Use the Formulas demo
to experiment with calculations.

Drag from A1 to B1 and right-click anywhere inside the selection to keep
both cells selected. Right-clicking outside selects the new cell.
Copy the range, select A2 and choose **Edit → Paste**. Check the preview,
then choose **Confirm paste**. **Undo** reverses both cells together.
Clipboard permissions depend on the browser. When menu access is denied,
focus the grid and use Ctrl+C and Ctrl+V or their Command equivalents.
Paste reads plain tab-separated rows. Quoted and multiline fields do not reliably round-trip.
The blank sheet also adds **File → Download XLSX** and **Format → Bold**.
Reloading the playground resets the local document.

## Embed the defaults

Both surfaces are optional. The shared DOM renderer supplies keyboard
navigation, placement, clipboard access and cleanup for React too.

```ts
import { mountWorksheet } from "@dattam/dom";
import "@dattam/dom/style.css";

const unmount = mountWorksheet(host, {
  presenter,
  rows: 40,
  columns: 12,
  menus: true,
});
// When the host closes, call unmount() before presenter.dispose().
```

The same defaults are available in React.

```tsx
<WorksheetGrid presenter={presenter} rows={40} columns={12} menus />
```

## Choose commands or add your own

Pass a configuration in place of `true`. Each list sets the order.
A null separates groups. Omit a surface to keep its defaults or use
an empty list to turn it off.

```ts
import { worksheetMenus, type WorksheetMenuConfig } from "@dattam/core";

const menus: WorksheetMenuConfig = {
  bar: [
    { label: "Edit", items: ["undo", "redo", null, "copy", "paste"] },
    { label: "Tools", items: ["app:inspect"] },
  ],
  context: [...worksheetMenus.context, null, "app:inspect"],
  commands: [
    {
      id: "app:inspect",
      label: "Inspect cell",
      enabled: ({ snapshot }) =>
        snapshot.range.rows === 1 && snapshot.range.columns === 1,
      run: ({ snapshot }) => console.log(snapshot.sheetId, snapshot.selection),
    },
  ],
};
```

Built-in IDs are `undo`, `redo`, `copy`, `copyCsv`, `paste`, `first`,
`rowStart` and `columnStart`. Unknown references and duplicate command
definitions fail during setup. Use the supplied snapshot in synchronous
availability checks so a right-click on another cell sees the new target.
Keep checks cheap and free of side effects. Actions are unavailable during
an edit or paste review. The host owns permission checks for custom actions.

For a separate menu host use `bindWorksheetMenus(host, table, presenter, menus)`
and call its cleanup on unmount. For a custom renderer use
`createWorksheetMenus(presenter, clipboard, menus)` to read `items` and
invoke `run`. Dispose the menu model before its presenter.
