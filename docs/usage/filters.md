# Filter a data region

Open **Filter inventory** to work with a sample worksheet. Choose another source under **Developer details**. Select the filter beside Item, choose Contains, type tea and press Enter. Choose a second field in the sidebar to narrow the results. Escape returns to the opener. Select the Stock heading to sort. Double-click to edit, Enter to save or Escape to cancel.

Use a separate view per grid. A host supplies authorized rows with unique IDs, field descriptors and synchronous change notifications.

```ts
import { createFilterView } from "@dattam/core";
import { mountFilterGrid } from "@dattam/dom";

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

In React render `<FilterGrid view={view} />` from `@dattam/react` and dispose the presenter when the owning host closes. Load the shared DOM stylesheet.

- To edit, implement `write(id, field, value)` using the host editor. Validate and commit there. Throw on rejection. Notify on changes, including undo and calculation. A source change during editing invalidates the pending write. Cancel and reopen to edit the latest value.
- Use physical worksheet row numbers as IDs in a fixed region. Supply calculated values for formulas and reject writes to protected cells. Recreate the region after structural changes. Filters and sorting never modify underlying row order, formula references or export metadata.
- Movement and Shift selection follow visible rows. Copy emits visible TSV with formula-like strings protected, capped at 50,000 cells and 1 MiB. The host must authorize the entire input for display and copy. Bulk paste and fill are unavailable. The view renders 32 rows at a time. Use Page Down or Page Up for larger regions.
- Filter changes rescan the region before sorting. The playground measures two predicates and one reapplication separately, excluding rendering. Text records keep text ordering. Numeric comparisons require numeric values.
