# Filter a data region

## Sort and filter in the spreadsheet

1. Open **Spreadsheet → Sales** with the original 2 in C2. Click C2, then choose **Data → Sort and filter**. With the starter data, the suggested range A1:G9 keeps the total in row 10 out of the list. Leave **First row has headers** checked and choose **Open list**.
2. Click **Units** twice for descending order. Click the funnel beside **Region**, choose **Equals**, enter `East` and apply. Add a second filter for **Units** greater than `1`. The two visible sales have worksheet row numbers 8 and 2, in that order.
3. Double-click the 3 in Units on row 8. Enter `1` and choose **Save edit**. The row leaves the results. **Undo** brings it back. Select a block and press Ctrl+C or Command+C to copy just the visible values. Formula columns show calculated amounts and stay read-only.
4. Choose **Clear filters** to recover from an empty result. Click the sorted heading a third time for source order. **Back to sheet** returns to the original selection. Only edits change the sheet and its history.

On a new sheet, enter Tea in C11 and Cake in C12. Select C11:C12,
open the list and clear **First row has headers**. The heading is now C.
Click it once to put Cake first. Edit that first cell and return to the
sheet to see the change in C12. Use Enter or **Save edit** to commit
and Escape or **Cancel edit** to discard. Escape also closes the
filter panel or returns from the list when focus is on a grid cell.

### Embed a list over a workbook

```ts
import {
  createAuthoredWorkbook,
  createWorkbookPresenter,
  createWorksheetList,
} from "@dattum/core";
import { mountFilterGrid } from "@dattum/dom";
import "@dattum/dom/style.css";

// Use a new, locally authored workbook you trust.
const { editor, entry } = createAuthoredWorkbook({
  source: "new",
  workbook,
  formulas: true,
});
const presenter = createWorkbookPresenter(editor, { entry });
const list = createWorksheetList(presenter, {
  range: "A1:G9",
  header: true,
});
list.sort("Units");
const unmount = mountFilterGrid(host, list);

// When closing the list, keep presenter for the worksheet.
unmount();
list.dispose();
// Release presenter when closing the workbook.
presenter.dispose();
```

React hosts can render `<FilterGrid view={list} />`. Give the active
editor sole keyboard focus. Disable competing history and navigation
actions while `list.getSnapshot().editing` is true.

- Provide a local rectangle within the used bounds. Merges are unsupported. Allow up to 100,000 data rows, 256 columns and one million cells including headers. Labels must be unique literal text after trimming and ignoring case, up to 128 characters each.
- Sort and filter by raw value. A field with one scalar type can contain blanks, which sort last. Use `list.display(visibleRow, column)` to read formatted text. A formula, error, empty or mixed field has a `blocked` explanation. Other fields remain usable.
- The edit field starts with a raw value. Enter `0.125` to store the fraction in a percent column. Use `true` or `false` in a Boolean column. Text starting with an equals sign stays text. Resolve an invalid draft or cancel it. A workbook change during an edit makes that draft stale.
- Copy returns displayed TSV. Each physical coordinate must pass the worksheet's copy policies. The list omits formula source and protects text that could be interpreted as a formula. The limit is 10,000 visible cells and 1 MiB. Paste into one editor at a time.
- The list follows edits and undo on the same document. Changing sheets, entering the worksheet editor, reviewing paste, changing headers, data types or structure, or creating an overlapping merge retires it. Check `getSnapshot().status` and `reason`, dispose and reopen. Sorting and filters stay local to the view.
- To compare sizes, open **Filter inventory → Developer details → Measure a worksheet list**. Each size uses three columns, a reverse numeric sort, two filters and a 25-row copy. The downloadable report includes setup, editing, undo, an unrelated change, disposal and browser details. The worker excludes rendering. Formula columns need a fresh read when an outside input changes.

## Supply your own records

Open **Filter inventory** to work with a sample worksheet. Choose another source under **Developer details**. Select the filter beside Item, choose Contains, type tea and press Enter. Choose a second field in the sidebar to narrow the results. Escape returns to the opener. Select the Stock heading to sort. Double-click to edit, Enter to save or Escape to cancel.

Use a separate view per grid. A host supplies authorized rows with unique IDs, field descriptors and synchronous change notifications.

```ts
import { createFilterView } from "@dattum/core";
import { mountFilterGrid } from "@dattum/dom";

const view = createFilterView({
  fields: [{ field: "Item", type: "text" }],
  read: () => [
    { id: "a", values: ["Tea"] },
    { id: "b", values: ["Coffee"] },
  ],
  subscribe: () => () => {},
});
view.filter({ field: "Item", op: "contains", value: "tea" });
const unmount = mountFilterGrid(host, view);
// When closing the region
unmount();
view.dispose();
```

In React render `<FilterGrid view={view} />` from `@dattum/react` and dispose the presenter when the owning host closes. Load the shared DOM stylesheet.

- To edit, implement `write(id, field, value)` using the host editor. Validate and commit there. Throw on rejection. Notify on changes, including undo and calculation. A source change during editing invalidates the pending write. Cancel and reopen to edit the latest value.
- Use physical worksheet row numbers as IDs in a fixed region. Supply calculated values for formulas and reject writes to protected cells. Recreate the region after structural changes. Filters and sorting never modify underlying row order, formula references or export metadata.
- Movement and Shift selection follow visible rows. Copy emits visible TSV with formula-like strings protected, capped at 50,000 cells and 1 MiB. The host must authorize the entire input for display and copy. Bulk paste and fill are unavailable. The view renders 32 rows at a time. Use Page Down or Page Up for larger regions.
- Filter changes rescan the region before sorting. The playground measures two predicates and one reapplication separately, excluding rendering. Text records keep text ordering. Numeric comparisons require numeric values.
