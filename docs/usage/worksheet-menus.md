# Worksheet menus and in-cell editing

Open **Spreadsheet**. On **Sales**, click C2 once, type 4 and press Enter.
E2 changes to $18.00 and E10 to $99.00. Select E2 to see its source in
the value bar. On **Inventory**, changing the stock or reserved quantity
updates the available count. Finish or cancel edits and paste previews
before changing sheets. Undo applies across sheets within a workbook.

Choose **File → New blank workbook** to practice on an empty sheet.
The workbook picker beside Dattam switches between open documents,
including your edited sales workbook. Working copies live in memory in
this tab. Use **File → Download XLSX** before a reload or closing a copy.
**File → Close workbook** asks before discarding a new workbook. The
starter stays available throughout the session.

Type Tea in A1, press Tab, type 12 in B1,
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
The blank worksheet accepts text in empty cells. Use the **Calculate a sales total** demo
to experiment with calculations.

Drag from A1 to B1 and right-click anywhere inside the selection to keep
both cells selected. Right-clicking outside selects the new cell.
Copy the range, select A2 and choose **Edit → Paste**. Check the preview,
then choose **Confirm paste**. **Undo** reverses both cells together.
Clipboard permissions depend on the browser. When menu access is denied,
focus the grid and use Ctrl+C and Ctrl+V or their Command equivalents.
Paste reads plain tab-separated rows. Quoted and multiline fields do not reliably round-trip.
The spreadsheet also offers **File → Download XLSX** and **Home → Font → Bold**.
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

## Home ribbon

Choose **Home** to collapse or expand the ribbon. Select a range, then use
**Bold** in the Font group. Ctrl+B or Command+B toggles the same command.
Italic and Underline use I and U with the same modifiers. An inactive button
applies a style to all selected cells. A mixed button does the same. Press
again to remove that property. Clear styles removes visual styling and
leaves number codes intact.

Use `menus={{ ribbon: true }}` in React or `menus: { ribbon: true }` in
a DOM mount. A custom ribbon can use the same commands as the menus.

```ts
import { homeRibbon, type WorksheetMenuConfig } from "@dattam/core";

const compact: WorksheetMenuConfig = {
  ribbon: [
    homeRibbon[0],
    { label: "Font", items: ["bold", "italic", "underline"] },
    { label: "Alignment", items: ["left", "center", "right", "wrap"] },
  ],
  context: ["copy", "paste"],
};
```

The example keeps formatting out of the right-click menu. The built-in
color controls toggle a yellow fill and red text. Borders apply to every
cell. Use arrow keys to navigate the toolbar and Escape to return to the
grid. Finish editing or paste review before formatting. Paste transfers
plain values. The format controls preserve unrelated properties by working
on rectangles of equal style. They disable on heterogeneous styles hidden
by a merge or when the selection requires more than 1,024 rectangles.
