# Track changed cells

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
import { createDirtyTracker } from "@dattam/core";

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
