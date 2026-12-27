# Track changed cells

## Review changes in Spreadsheet

1. On Sales change C2 from 2 to 4. E2 recalculates to $18.00.
2. Open **Edit → Review changes**. The list shows C2 changing from 2 to 4. Turn on **Mark changed cells** to see a corner flag on C2. Close
   the pane and the flag stays visible.
3. On Inventory change C2 from 4 to 7. Reopen **Edit → Review changes**.
   Choose Sales and select C2 to jump back. Choose Inventory in the pane
   to review its change.
4. Choose **Set new baseline** and **Confirm baseline**. This starts a new
   comparison across the whole workbook. Undo restores 4 on Inventory
   and now reports a change from 7 to 4. Redo clears the change.

This is a local comparison. Accepting a baseline keeps the undo history
and leaves files on disk alone. Downloading a file leaves the comparison
unchanged. Each new workbook and each imported file has an independent
baseline. Reloading the page discards all open workbooks.

The pane compares stored values and formula text by address. It omits
recalculated results. Inserting a row can change many addresses. A merged
cell jump selects the current anchor. Formatting, stored layout, conditional
rules and named tables appear as workbook flags. Adding an empty worksheet
shows **Sheet added or removed** even with zero changed cells. Undoing
creation hides that sheet's cell changes. Redo compares it against the
same baseline. **Sheet visibility** indicates a difference from the accepted
state. Hide a sheet and show it again to clear that flag. Its cell edits
remain in the review. Temporary zoom, manual
resizing, filtering and sorting are view settings. The pane lists the
first 100 changed cells per sheet. Long values are shortened.

## Add a change review to your host

Create one review with the document. Reuse it across view mounts and
dispose it before disposing the presenter.

```ts
import { createWorksheetChanges } from "@dattum/core";

const changes = createWorksheetChanges(editor, presenter);
function refresh() {
  const snapshot = changes.getSnapshot();
  const { sheetId } = presenter.getSnapshot();
  renderReview(snapshot, changes.sheetCount(sheetId), changes.list(sheetId));
}
const stop = changes.subscribe(refresh);
// Worksheet navigation changes the view independently of edits.
const stopView = presenter.subscribe(refresh);
refresh();

// Capture this when opening a confirmation.
const expected = changes.getSnapshot();
if (await confirmNewBaseline()) {
  if (!changes.accept(expected)) showReviewAgain();
}

// When closing the workbook
stopView();
stop();
changes.dispose();
```

Pass a row returned by `changes.list(sheetId)` directly to
`changes.jump(row)`. It returns false for a stale or copied row, a pending
edit or a paste review. Check that the host still shows the same document
before accepting or jumping. Use `changes.setMarked(true)` to request
markers and test mounted positions with `changes.hasCell(position)`.

The total and the accepted baseline include hidden worksheets. The
`hiddenCells` count in `changes.getSnapshot()` reports how many changed
cells are on those sheets. Sheet choices, per-sheet counts, comparison values,
markers and jumps cover visible worksheets. A trusted host that needs every
change can use `createDirtyTracker` directly. Read `snapshot.visibility`
separately from `snapshot.sheets`, which tracks added and removed sheets.
Accepting one cell leaves the visibility flag unchanged.

Comparison values require raw JSON copy access. Formula text also requires
trusted formula editing and explicit permission to copy source. Cached
formulas show a protected label and, when allowed, a potentially stale
result. A change subscriber can run before the presenter refreshes.
During that interval, comparison values are hidden. Subscribe to the
review for a consistent view. Only give the editor or its change source
to trusted code with full read access.

In **Format percentages → Developer details**, run **Measure changes**
with 50,000 or 100,000 rows. Download the report to compare one edit per row
in column A, 20 style changes with 512 existing format ranges, 20 bounded reads,
a jump to a different sheet and a baseline reset. The worker excludes
rendering. Repeat under the same conditions before comparing results.

## Try different host integrations

In **Paste a range**, choose **Restock +10**. A dot marks B2. Open **Developer details** and choose **Start save**,
restock again and choose **Finish save**. The second edit remains unsaved.
Undo it to return to the simulated saved state. **Fail save** leaves the
previous baseline in place. Hiding markers affects only the plugin display.
In **Strict**, change a value and sort the column. The marker follows its
record. A label-only schema change can make the document dirty with zero
dirty cells.

## Subscribe from JavaScript

A trusted plugin can subscribe directly to a workbook, spreadsheet or record
editor. A committed batch emits once, including undo and redo. An editor can
have multiple independent listeners. Rejected edits, unchanged values, draft
text, selection, resizing and sorting emit no data change.

```js
const stop = editor.subscribeChanges((batch) => {
  for (const change of batch.changes) {
    if ("id" in change) {
      refreshRecord(change.id, change.field);
    } else {
      refreshCell(change.sheetId, change.row, change.column);
    }
  }
  if (batch.schema) refreshColumns();
});

// When the plugin detaches
stop();
```

A batch includes revision, origin, transaction ID when available, and
immutable changes with previous and current values in `previous` and `value`.
Only grant access to plugins authorized to read that data. Avoid logging
values. Workbook coordinates are zero-based. Standalone sheets omit
`sheetId`. Record identity uses the ID and field. A change subscription
delivers events in revision order, even when a listener triggers another
write. Read the batch itself for exact transitions.

## Track a save checkpoint

```js
import { createDirtyTracker } from "@dattum/core";

const tracker = createDirtyTracker(editor);
const unsubscribe = tracker.subscribe(() => {
  const { dirty, count, schema, saving } = tracker.getSnapshot();
  renderIndicator({ dirty, count, schema, saving });
});

async function saveWorkbook() {
  const snapshot = editor.getWorkbook();
  const token = tracker.checkpoint();
  try {
    await persist(snapshot);
    return tracker.acknowledge(token);
  } catch (error) {
    tracker.fail(token);
    throw error;
  }
}

// When the editor closes
unsubscribe();
tracker.dispose();
```

The baseline starts when the tracker attaches. Capture the immutable document
immediately before starting a checkpoint, since a subscriber can edit during
notification. Only the most recent pending token can succeed. Serialize
writes or enforce storage revisions to prevent late writes overwriting newer
data. Acknowledging a token marks exactly that snapshot clean. A data-only
download is insufficient evidence of a complete save.

Use `hasSheet("inventory")`, `hasRow({ sheetId: "inventory", row: 1 })` or
`hasCell({ id: "p1", field: "stock" })` for direct lookups. `list(25)` returns
at most 25 identities without data values. The default limit is 100 and
the maximum is 10,000. The tracker stores original values for changed cells
and a second set of changes while saving. Dispose it before replacing the
editor. This API covers local data and schema changes. Persistence and
network delivery belong to the host.

## Find changes on one sheet

Use a worksheet ID to list addresses within a workbook. The tracker indexes
net changes as they arrive. Edits on other sheets do not use up your limit.

```ts
const count = tracker.sheetCount("sales");
const cells = tracker.listSheet("sales", 25);
```

The list returns the first 25 changed coordinates in first-change order.
Reverting a value removes its address. Changing it again appends it to the
end. The default limit is 100 and the maximum is 10,000. Omit the sheet ID
for a standalone spreadsheet. For developer-defined record fields use
`tracker.list()` and `hasCell({ id, field })`.

Disposal releases the current comparison index. Previously returned
snapshots stay unchanged.
