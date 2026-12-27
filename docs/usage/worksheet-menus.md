# Worksheet menus and in-cell editing

Open **Spreadsheet**. On **Sales**, click C2 once, type 4 and press Enter.
E2 changes to $18.00 and E10 to $99.00. Select E2 to see its source in
the value bar. On **Inventory**, changing the stock or reserved quantity
updates the available count. Finish or cancel edits and paste previews
before changing sheets. Undo applies across sheets within a workbook.

Choose [**Insert → Sheet**](spreadsheet.md#add-and-find-sheets) or use
the plus beside **All sheets**. Both use the same
[sheet command](embedding.md#add-sheet-controls).

Use **View → Hide sheet** to leave the active worksheet and **View → Hidden
sheets** to bring it back. The two commands are also available in **All
sheets**. A file opened with permission to restore worksheets offers only
**Hidden sheets**. See [the menu and tab example](embedding.md#connect-a-view-menu-and-sheet-strip)
to share these actions in an embedded editor.

Use [**Format → Conditional formatting**](number-formats.md#conditional-formatting)
to highlight orders that reach a threshold.
Choose [**Edit → Review changes**](changes.md) to compare stored values.

Choose [**Data → Sort and filter**](filters.md#sort-and-filter-in-the-spreadsheet)
to work with a selected list. The original worksheet row numbers stay visible
after sorting, and each edit updates its source cell.
Use [**Data → Create table**](tables.md#create-a-table-on-your-worksheet)
to name a header range and optionally calculate the last column.
**Data → Tables** selects the range or adds a record when space is available.
Use [**Data → Pivot table**](tables.md#summarize-a-range-or-table) to
group the full range or a named table. Choose a result to inspect its
source records. Refresh the report after editing the sheet.

Choose **File → New blank workbook** to practice on an empty sheet.
Choose [**File → Open XLSX**](workbooks.md#open-a-file-in-spreadsheet)
to open a local workbook in its own view. **Review import** shows warnings
and offers the original file and, where possible, a data-only copy.
Choose **File → Switch to Sales workbook** to return to the sample.
The File menu lists the other open workbooks, **All playgrounds** and
[**Developer demos**](spreadsheet.md#examples-with-separate-data).
Choose **Go to → Show steps** to open instructions for this workbook.
Press Escape to dismiss them. Working copies live in memory in
this tab. Use **File → Download XLSX** on Sales or a new workbook before
a reload or closing a copy. **File → Close workbook** asks before discarding
a new or imported workbook. The
starter stays available throughout the session.

Jump directly to an address from **Go to → Go to cell**. Try `$Z$50000`,
`XFD1048576` or `a1`. Letter case and optional dollar signs are accepted.
Choose a single cell on the current sheet. A malformed address keeps the
dialog open for correction. Escape returns without changing the selection.
For a rectangle or a different sheet, use the [name box](spreadsheet.md#jump-with-the-name-box)
beside the formula bar. This also works in imported workbooks on the main
Spreadsheet page. The standalone workbook demo keeps its local Go to cell form.

Use [**Edit → Copy options**](ranges.md#copy-a-selection) on either view
to preview TSV, CSV, HTML or JSON from the current selection.

Type Tea in A1, press Tab, type 12 in B1,
then press Enter. Double-click A1 or press F2 to change the existing text.
Press Escape to discard the draft. The value bar above the sheet edits
the same draft. Selecting another cell commits a valid change.

| Action                          | Keys                                                       |
| ------------------------------- | ---------------------------------------------------------- |
| Replace the current value       | Start typing in a selected cell                            |
| Edit existing text              | F2 or Enter                                                |
| Commit an in-cell edit and move | Enter moves down, Tab moves right, Shift+Tab moves left    |
| Add a line to text              | Alt, Ctrl, Command or Shift with Enter                     |
| Reach menus during editing      | F10, then Down                                             |
| Open the selection menu         | Shift+F10 or Context Menu                                  |
| Select the current column       | Ctrl+Space                                                 |
| Extend a column selection       | Shift+Left or Shift+Right, or Shift+click a column heading |
| Return to the anchor cell       | Escape                                                     |
| Close a menu                    | Escape                                                     |

While editing existing text, arrow keys move the caret. During typed
replacement, an unmodified arrow commits the value and moves. Scrolling
an edited cell out of an imported workbook window leaves the draft in
the value bar. Formula and error cells in imported files remain protected.
The starter and new worksheets accept direct formulas. Double-click G2
on Sales to see [syntax highlighting](formulas.md#highlight-formula-syntax)
in both editors. Press Escape to return to the calculated amount.

Drag from A1 to B1 and right-click anywhere inside the selection to keep
both cells selected. Right-clicking outside selects the new cell.
Copy the range, select A2 and choose **Edit → Paste**. Check the preview,
then choose **Confirm paste**. **Undo** reverses both cells together.
Clipboard permissions depend on the browser. When menu access is denied,
focus the grid and use Ctrl+C and Ctrl+V or their Command equivalents.
Paste reads plain tab-separated rows. Quoted and multiline fields do not reliably round-trip.
The spreadsheet also offers **File → Download XLSX** and **Bold** on the toolbar.
Reloading the playground resets the local document.

## Embed the defaults

Both surfaces are optional. The shared DOM renderer supplies keyboard
navigation, placement, clipboard access and cleanup for React too.

```ts
import { mountWorksheet } from "@dattum/dom";
import "@dattum/dom/style.css";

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
import { worksheetMenus, type WorksheetMenuConfig } from "@dattum/core";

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
Keep checks cheap and free of side effects. By default, actions are unavailable
during an edit or paste review. For a trusted menu bar action that navigates
without writing or clearing the draft, set `whileEditing: true`. The host
remains responsible for permissions and preserving the pending edit. This
option has no effect on ribbon or context actions.

For a separate menu host use `bindWorksheetMenus(host, table, presenter, menus)`
and call its cleanup on unmount. For a custom renderer use
`createWorksheetMenus(presenter, clipboard, menus)` to read `items` and
invoke `run`. Dispose the menu model before its presenter.

## Switch toolbar layouts

The main spreadsheet starts with a single row of tools. Choose **View →
Grouped ribbon** to see tools under group headings, or **View → Compact
toolbar** to return. The check mark shows the active layout. Use the chevron
at the right to hide or restore the tools. The layout follows you between
workbooks during this visit. Your selection, draft and undo history stay with
each workbook. On narrow screens, swipe along the toolbar to reach more tools.

Press F10 in the worksheet to focus File. Use the arrow keys to reach View
and choose a layout with Enter. On the toolbar, Left and Right move between
controls, Home and End reach either edge, and Escape returns to the sheet.

To enable both layouts in a DOM or React host, create the toolbar once and
pass it with your menu configuration.

```ts
import { fontTools, worksheetMenus } from "@dattum/core";
import { createWorksheetToolbar } from "@dattum/dom";
import "@dattum/dom/style.css";
import "@dattum/dom/toolbar.css";

const toolbar = createWorksheetToolbar();
const fonts = fontTools({ repeatColors: true });
const menus = {
  toolbar,
  bar: [...worksheetMenus.bar, toolbar.group],
  ribbon: fonts.ribbon,
  commands: [...fonts.commands, ...toolbar.commands],
};
```

Pass `menus` to `mountWorksheet`, `WorksheetGrid` or `WorkbookSheet`. In
React, keep the controller stable across renders. Start with a grouped ribbon
using `createWorksheetToolbar({ layout: "ribbon" })`. Read `toolbar.getLayout()`
or call `toolbar.setLayout("compact")` to switch every surface using this
controller. Omit the View group and its commands if your host handles switching.
Both layouts render the configured items in the same keyboard order. Override
`--dattum-tool-bg` on `.dattum-toolbar` to change the compact strip's tint.

The toolbar controller supplies short captions for currency, percent
and digit grouping. A custom ribbon without the controller uses the
command labels for those items. AutoSum and Show Formulas display their
icons in both layouts, including ribbons embedded without a controller.

## Change the worksheet view

Open **View** on Sales. Uncheck **Gridlines** to hide the default cell
lines. Column letters, row numbers, selection edges and any borders you
applied stay visible. Uncheck **Formula bar** to work in the grid alone.
Double-click a cell or press F2 to edit in place. Paste confirmation stays
available. If you switch workbooks during a draft, the bar can reappear
temporarily when you return so that you can finish or cancel the edit.

Choose **Zoom 150%** to enlarge the cells. **Zoom 100%** resets the scale.
The toolbar, menus and browser zoom stay independent. Use F10 to reach the
menu bar, arrow keys to reach View and an item, and Enter to choose it.
While editing you can change zoom or gridlines. Finish or cancel the edit
before hiding the formula bar.

These three preferences follow the active workbook across sheet changes
and visits to another example in this tab. Try **File → New blank workbook**
to start with defaults. Undo and redo affect workbook changes. Saved files
omit these local view preferences.

### Embed view controls

Use a presenter you own. Include the optional stylesheet and binding on
each surface that should reflect its display settings.

```ts
import { viewTools } from "@dattum/core";
import { bindWorksheetView, mountWorksheet } from "@dattum/dom";
import "@dattum/dom/style.css";
import "@dattum/dom/view.css";

const display = viewTools(presenter);
const options = {
  presenter,
  rows: 80,
  columns: 26,
  view: bindWorksheetView,
  menus: { bar: [display.group], commands: display.commands },
};
const stop = mountWorksheet(host, options);
display.setZoom(125);
// Later, unmount the surface before disposing its presenter.
stop();
```

For React use `<WorksheetGrid {...options} />` with the same options.
To combine the settings and [toolbar layouts](#switch-toolbar-layouts),
join their group items with a `null` separator and include both command
lists. The supported zoom levels are 50, 75, 100, 125, 150 and 200.
Scale applies to a fixed-size projection. A large viewport at low zoom
can show unused space beyond the last mounted cell. Use the arrow keys
to move the projection or configure more rows and columns within the
10,000-cell limit.

Read `display.getSnapshot()` or call `display.subscribe(listener)` and
keep the returned cleanup function. Use `setFormulaBar(false)` or
`setGridlines(false)` to change those preferences from your own controls.
Create a second presenter on the same editor for a separate view. Stop
subscriptions on unmount. Calls that change settings after presenter
disposal throw.

## Insert rows and columns

Open the starter spreadsheet, choose C3 and select **Insert → Insert rows
above**. The total moves to E11. Its formula becomes `=SUM(E2:E10)`.
Enter 7 in E3 and the total changes from $90 to $97. Undo twice to restore
the original sheet.

For two new rows, select rows 2 and 3 together and right-click either number.
Choose **Insert rows above**. For columns, right-click a letter and use
**Insert columns left** or **Insert columns right**. You can also use
Shift+F10 from a selected cell. A rectangular selection supplies its height
for row commands and its width for column commands. Select the corresponding
headings or a rectangle for each axis.

To add these commands to a worksheet with an authored entry capability,
include the group and commands in the menu configuration.

```ts
import { insertionTools } from "@dattum/core";

const insert = insertionTools();
const menus = {
  bar: [insert.group],
  context: insert.group.items,
  commands: insert.commands,
};
```

Pass `insertionTools({ policy })` for a host reference policy. Moving or
rewriting formulas also requires formula entry. A stored column width follows
the data, while dragging a separator changes the size at that screen
coordinate. Inserting inside a formatted range extends it. Inserting into
completely unused space changes only the selection and preserves redo.
See the [structural edit limits](formulas.md#insert-rows-or-columns-and-retarget-references)
for cache, history and metadata restrictions.

## Delete rows and columns

In a fresh **Sales** workbook, select C2 and choose **Edit → Delete rows**. The question
names row 2 and warns that six of the seven populated cells are outside
your selection. Cancel is initially focused. Press Enter or Escape to
leave the sheet unchanged. Open the dialog again and choose **Delete**.
Coffee moves up, and the total in E9 is $81. One undo restores the Tea
order and the $90 total in E10.

Whole-line deletion also works from the context menu. Select adjacent
headings to remove several lines together. Right-click a selected heading,
or press Shift+F10 from a cell. Check the range in the question before
confirming. To keep the layout and remove only the selected values, use
**Clear contents** or the Delete key.

Try deleting column C. The question warns about eight formulas that would
contain `#REF!`. Those formulas stop XLSX download. Undo the deletion or
repair the formulas before saving. An empty line can still affect later
data, a formula range, stored widths, merges and formatting. No question
is needed when there is no effect on the document.

### Embed a confirmation

Use a formula-enabled authored workbook for editing formulas. The host
provides the dialog and chooses what to display. Include the sheet and
entire affected lines, occupied cells outside the selection, geometry,
broken references and undo warnings. The callback may return a Promise.

```ts
import { deletionTools, type DeletionSummary } from "@dattum/core";

function deleteMenus(ask: (details: DeletionSummary) => Promise<boolean>) {
  const commands = deletionTools({ confirm: ask });
  return {
    bar: [commands.group],
    context: commands.group.items,
    commands: commands.commands,
  };
}
```

Only `true` accepts. The menu rejects stale approvals after a new selection,
sheet, revision, or policy version. Dispose menus before disposing the
presenter, and settle any open host dialogs on unmount. An optional
`policy` follows the same contract as insertion. To integrate with your
own controls, use [reviewDeletion](formulas.md#review-a-deletion).

## Clear and merge cells

In a fresh **Sales** workbook, select C2 through E2 and press Delete. The total in E10
changes from $90 to $81. Choose **Undo** once to restore the values, the
formula and the total. The same **Clear contents** action is in **Edit**,
the context menu and the toolbar. While typing, Delete edits the text.

To make space for a title, type `Tea` in A12. Select A12 through C13 and
choose **Edit → Merge cells**. Double-click the merged cell to revise the
title in place. Press Enter to commit, select A12 again and choose
**Unmerge cells** to restore the individual cells.
You can also use the two table icons near the right end of the toolbar.

- Only the top-left cell keeps its contents. The playground asks before
  discarding other values. Embeds can opt into that workflow below. Choose a
  rectangle up to 256 rows and 256 columns. A workbook can hold up to 256 merges
  and stored widths combined, covering up to 100,000 merged positions.
- A merged endpoint widens the highlighted rectangle. For example, dragging
  from C2 to a merged B1:C1 selects B1:C2, including B2. Review the range
  by the value bar. A merge crossed only in part inside a larger selection
  blocks the command. Unmerge separates all complete merges in the range.
- Clear keeps formats and layout. It accepts whole rows and columns up to
  100,000 populated cells per action. Earlier undo steps can expire when
  history reaches 100,000 cell changes. An empty clear preserves redo.
- These actions reject table intersections. Clear protects errors, cached
  formulas and any formula in a view with scalar entry only.

### Add these commands to a host

Give a trusted new workbook an entry capability. The DOM and React bindings
accept the same configuration. Include the group in `ribbon` with the toolbar
controller to get icons and the Delete shortcut. A host can place individual
IDs in other menus.

```ts
import {
  cellTools,
  createAuthoredWorkbook,
  createWorkbookPresenter,
} from "@dattum/core";
import { createWorksheetToolbar } from "@dattum/dom";
import "@dattum/dom/style.css";
import "@dattum/dom/toolbar.css";

const { editor, entry } = createAuthoredWorkbook({
  source: "new",
  workbook,
  formulas: true,
});
const presenter = createWorkbookPresenter(editor, { entry });
const cells = cellTools();
const menus = {
  toolbar: createWorksheetToolbar(),
  bar: [cells.group],
  context: ["clearContents"],
  ribbon: [cells.group],
  commands: cells.commands,
};
```

Pass `presenter` and `menus` to the worksheet. Unmount it and call
`presenter.dispose()` when closing the workbook.

### Ask before removing values

On the spreadsheet playground, open **Sales**, select C2 through E2 and
choose **Format → Merge cells**. The warning identifies C2 as the cell to keep
and counts the two values that would be removed, including one formula.
**Cancel**, Escape and the close button leave the selection untouched.
Choose **Merge** and E10 changes from $90 to $81. **Undo** restores both
values, the formula result and the original layout together. **Unmerge cells**
alone separates cells and leaves the discarded values empty.

Check **Don't show again for 5 minutes in this workbook** to skip this warning
for subsequent merges. The clock starts on a successful change. Later merges
do not extend it. Switching sheets or returning to the same workbook keeps
the interval. Another workbook, even a copy with the same name, has its own
decisions. Closing the workbook or reloading the playground forgets them.
While the warning is muted each successful removal still reports the range
and count. Use the notice's **Undo** before making another edit.

### Configure feedback in an embed

The default `cellTools()` rejects any merge that would discard data. To enable
review, replace the `cells` declaration in the example above. Supply a live
view for the current workbook. Your host owns the dialog, notification region
and active document. The same channel can handle deletion and other decisions.

```ts
import {
  createDeadlines,
  createFeedback,
  reviewedMerge,
  type ConfirmationRequest,
  type FeedbackMessage,
  type MergeSummary,
} from "@dattum/core";

// The host supplies these UI callbacks.
declare function show(request: ConfirmationRequest<MergeSummary>): void;
declare function hide(request: ConfirmationRequest<MergeSummary>): void;
declare function announce(message: FeedbackMessage): void;

const deadlines = createDeadlines<symbol>(); // once per open document
const feedback = createFeedback<MergeSummary>({
  present: show,
  dismiss: hide,
  notify: announce,
});
const cells = cellTools({ merge: reviewedMerge({ feedback, deadlines }) });
```

- Render the message as text, show the range, lost formula count and undo
  consequences from `request.detail`, and focus Cancel. On explicit acceptance
  call `request.answer("accept")`. Only offer a checkbox when `request.muteLabel`
  exists. Start with it unchecked. Use `"mute"` for acceptance with the box
  checked. Answer `"cancel"` on every dismissal, including Escape.
- Only one decision can be pending. Presenting a second request cancels that
  second request. A missing or failed presentation cancels safely. In `hide`,
  remove only the specified request. Dispose the channel on view teardown
  with `feedback.dispose()` or pass an `AbortSignal` when creating it.
- Pass a separate signal to `await feedback.confirm(question, signal)` when
  a single question can expire. For example, abort it if the active tab
  changes during a download review. The pending answer becomes `"cancel"`,
  the view receives a dismissal and later prompts can still open. Check the
  signal and the current document after awaiting the answer. Aborting cannot
  revoke an answer that has already settled.
- Omit `deadlines` for a warning on every destructive merge. If enabled,
  retain the store across view changes and call `deadlines.dispose()` on
  document close. For other decisions use your own key, duration and store.
  `active(key)` checks both wall and elapsed time without scheduling a timer.
- Report command failures through your host. For an Undo button, recheck
  the active document, sheet, `snapshot.revision === message.undoRevision`,
  `snapshot.canUndo` and `snapshot.mode === "navigate"` at click time.
  Use `message.undoLabel ?? "Undo last change"` as its accessible name.
  Reviewed merges supply “Undo merge”. Use a specific label for other edits
  when several actions share the same feedback area.
- Pass a `policy` to `reviewedMerge` to check read and write access across the
  full rectangle, including empty cells and the owner. The permission checks
  also run on undo and redo. Cached formulas and errors cannot be removed.
  Removing authored formulas requires formula entry. A retained formula and
  its dependents may recalculate. Reference addresses stay fixed.

For a custom workflow, call `reviewMerge(presenter, policy)`, display the
frozen `summary` and call `commit(true)` on approval. Call `cancel()` in a
`finally` block. Each review applies once to the original selection and
revision. It cannot confer editing rights. Use the same command path from
each button or menu so every surface enforces the decision.

To measure this path, open **Format percentages**, expand the developer
details and run **Measure merge**. The worker times review, commit, undo and
redo on a filled 256 by 256 rectangle at the end of 50,000 or 100,000 rows.
It verifies the restored values. Times exclude rendering and user input.

## Home ribbon

The basic embedding preset keeps a **Home** button to collapse or expand the
ribbon. Select a range, then use **Bold** in the Font group. Ctrl+B or Command+B toggles the same command.
Italic and Underline use I and U with the same modifiers. An inactive button
applies a style to all selected cells. A mixed button does the same. Press
again to remove that property. Clear styles removes visual styling and
leaves number codes intact.

Use `menus={{ ribbon: true }}` in React or `menus: { ribbon: true }` in
a DOM mount. A custom ribbon can use the same commands as the menus.

```ts
import { homeRibbon, type WorksheetMenuConfig } from "@dattum/core";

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

## Choose a font, size or color

On the main spreadsheet at `/spreadsheet/`, select B2 on Sales. Choose
**Georgia** under Font and **14** under Size. Open the arrow beside the bucket
to choose **Mint**. Pick **Blue** beside the underlined A. Select B3 and click
the bucket and the A themselves to reuse those colors. Each strip shows the
color its button will apply. A second click keeps the color in place.

The palette marks the current cell's color. Press Down on the paint button
or its arrow to open the palette. Use arrows to move, Enter to apply or Escape
to return. Each worksheet presenter remembers the last successful choice
even through Undo or a reset. The starting colors are Yellow and Red. A custom
renderer can call `paintColors(presenter).getSnapshot()` from `@dattum/core`
to read the remembered fill and text colors. Its `subscribe(listener)` method
returns a cleanup function. With `repeatColors` enabled, keep the built-in
palette keys or supply your own command handlers for additional colors.

Choose **Default size** to remove only the size. **Default font**, **No fill**
and **Automatic** reset their own attributes. Mixed means the selection has
different values. Custom means the selection shares a color outside the
palette. A selection with hidden styles under a merge may disable formatting.

```ts
import { fontTools, type WorksheetMenuConfig } from "@dattum/core";

const home = fontTools();
const menus: WorksheetMenuConfig = {
  ...home,
  // This host keeps only the font group and alignment.
  ribbon: [home.ribbon[1], home.ribbon[2]],
};
```

Pass `menus` to `mountWorksheet`, `WorksheetGrid` or `WorkbookSheet`. Use
`fontTools()` directly for all four groups. Load `@dattum/dom/style.css`.
The exported `fontFamilies` and `fontSizes` list the supported local fonts
and point sizes. Missing fonts use a local fallback. Fresh formatted XLSX
exports include selected names, sizes and RGB colors. Opening an existing
file still follows the importer's compatibility report.

For your own ribbon list, register a `MenuChoiceCommand`. Its `choices` are
ordered and have a unique `key`, a `label` and an optional `#RRGGBB` swatch.
Return the key, `undefined`, `"mixed"` or `"custom"` synchronously from
`current`. The two status strings are reserved. Each `choose` callback
receives the presenter, opening snapshot and selected key as `choice`.
For a custom renderer, call `model.run(id, "ribbon", { key, snapshot })`
with the same snapshot used to open the list. The model rejects a stale
selection, an unknown option and choices placed in the bar or context menu.

## Enter and format numbers

In the Sales workbook, select F2. It shows **12.5%**. The formula bar shows
**0.125**. Switch to **General** under **Number format (123)** and the cell shows
**0.125**. G2 still uses that same number to calculate the amount with tax.
You can also select a range and choose currency, comma grouping, a decimal
format, percentage precision, a date or a time. Dates and times use numeric
serials. For example, 0.5 with Time displays as 12:00:00.

| Action                                     | Stored number | Display |
| ------------------------------------------ | ------------: | ------: |
| Type 0.125 in General                      |         0.125 |   0.125 |
| Apply Percentage (0.0%)                    |         0.125 |   12.5% |
| Format an existing 10 as Percentage (0%)   |            10 |   1000% |
| Type 10 into a blank Percentage (0%) cell  |           0.1 |     10% |
| Type 0.1 into a blank Percentage (0%) cell |           0.1 |     10% |

The empty-cell examples follow [Microsoft’s guide to percentages](https://support.microsoft.com/en-us/excel/format-numbers-as-percentages-in-excel).
Dattum divides a directly entered magnitude of at least one by 100 in an empty
percentage cell. Editing a populated number starts from the raw value. In a
percentage cell you can also type a numeric value ending in `%` to divide it
by 100 explicitly. A format change, undo or reviewed paste never performs
this automatic division. Number formats leave text alone.

The main spreadsheet infers finite decimal and scientific notation using a
period and accepts TRUE and FALSE without regard to case. Leading zeros in
identifiers, surrounding spaces, more than 15 significant digits, overflow
and very small subnormal input stay text. Currency and date strings stay
text. Clear a cell with empty input. Begin with an apostrophe to keep literal
text such as `'123` or `'=1+2`. A single apostrophe stores an empty string.
On edit the bar adds an escape when necessary to preserve literal text.
Pasting tab-separated text previews the inferred scalar values before commit.
Pasted expressions stay literal. Confirm the whole batch or cancel it.

In the sample and new blank workbooks, type `=` to begin a formula in
the cell or bar. [See how to enable direct formula entry](./formulas.md#enable-direct-formula-entry)
for a trusted workbook. The scalar-only setup below keeps leading equals
signs literal.

### Select a row

Click a row number or press Shift+Space while navigating the worksheet.
Shift+click another number or use Shift+Up and Shift+Down to extend the
selection. The address shows whole rows, for example **5:54**. Press
Escape to return to the original cell. The shortcut leaves typing spaces
inside the cell editor alone. Use the divider at the bottom of the row
number to resize it.

Try selecting row 6 on Sales, clicking Bold and then Undo. The numeric
columns keep their alignment. In a new blank workbook, select rows 5
through 54, choose Percent style and type 10 into A5. The cell displays
10.0%. The same default extends to XFD54. Select B5, press Ctrl+Space and
choose Currency to change column B, including its intersection with those
rows. Use File → Download XLSX to save the formatted workbook.

Call `presenter.selectRow(4)` for row 5 and `presenter.selectRow(53, true)`
to extend through row 54. The snapshot reports `wholeRows` and the full
logical `range`. The selection and extent retain the focus column.

### Format a column

Click a letter above the sheet, or press Ctrl+Space in a cell. The address
changes to a range like **F:F**. Shift+click a second heading to include
adjacent columns. Drag the divider to resize as before. To set a default for
present and future entries, choose a number format under **Number format (123)**. Try Percentage
(0.0%) in a blank column, then type 0.125 and 007 in different cells. The
first shows 12.5% and the second stays text. Select just the first cell and
choose General to see its raw value. A later format on the whole column
replaces that exception.

Press Escape or click a cell to resume editing. Choose a smaller range for
copy or paste. Include the full height or width of a merged cell. Font
and alignment commands preserve other attributes as exceptions to the
row or column default. Choose a smaller range if those exceptions would
cover more than 10,000 cells, the selection requires more than 1,024
style regions or an edit would split a merge.

In a custom host, call `presenter.selectColumn(5)` for F, then
`presenter.selectColumn(7, true)` to extend to H. The snapshot reports
`wholeColumns` and the complete target in `range`. The selection and extent
keep the current row for keyboard focus. Inspect the returned Boolean and
snapshot error before running a command.

### Embed with typed entry

```ts
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  fontTools,
  numberTools,
} from "@dattum/core";

const { editor, entry } = createAuthoredWorkbook({
  source: "new",
  workbook: createWorkbook([{ id: "s", name: "Sales" }]),
});
const presenter = createWorkbookPresenter(editor, { entry });
const fonts = fontTools();
const numbers = numberTools();
const menus = {
  ribbon: [...fonts.ribbon, numbers.group],
  commands: [...fonts.commands, ...numbers.commands],
};
```

Pass `presenter` and `menus` to `WorksheetGrid` or `mountWorksheet`.
Unmount, then call `presenter.dispose()`. Reserve the entry handle for
trusted local views of that new workbook. An entry can change a free-form
cell’s scalar type. Validators still run and named table fields keep their
type checks. The change feed labels these edits `entry`. Ordinary writes,
version-one transaction proposals and presenters without the capability
retain their original type checks. Imported workbooks and collaboration
replicas keep their existing editing policies.

## Ribbon icons

The shared DOM and React ribbon renders built-in actions with selected
[Lucide](https://lucide.dev/) icons. Buttons keep their accessible names
and tooltips. Custom commands use their labels. The number shortcuts and
drop-down values remain text. Import the standard Dattum stylesheet for
theme colors and sizing. No icon service or additional runtime install is
required. Include `@dattum/dom`'s `THIRD_PARTY_NOTICES` file with redistributed
artwork. It contains the [Lucide and Feather notices](https://lucide.dev/license).
