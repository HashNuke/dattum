# Share literal edits

In **Collaboration**, pause deliveries. The initial named table is revision 1. Double-click C2 in Sam’s pane, enter 4 and press Enter. In Jo’s pane enter 6 in C2. Deliver newest first and compare Jo’s pending 6 with the accepted 4. Choose **Keep mine** and resume deliveries. Both panes should reach revision 3 with 6 in C2. Repeat delivery to check that revision 3 stays put.

## Connect a host

Version 1 rooms require every worksheet to be visible. The authority and replicas refuse snapshots and explicit edit bases with hidden worksheets. They also refuse a workbook with original `sourceHiddenSheets` counts, even when the current tabs are all visible. A rejected recovery snapshot leaves the current document and pending proposal intact. Keep such documents local. Removing the visibility field would expose the underlying data.

Give each ordered document stream a protocol version, document ID, epoch and engine settings ID. Change the epoch when restarting without the old receipt history. Authorize the entire workbook before giving anyone a snapshot. Authenticate participants through the host connection. Never derive the sender from the edit payload.

```ts
import { createWorkbookAuthority, createReplica } from "@dattum/core";

const room = {
  version: 1,
  document: "sales",
  epoch: "session-1",
  engine: "dattum-1",
} as const;
const host = createWorkbookAuthority(room, workbook, canWrite);
const client = createReplica(room, authenticatedUser, host.snapshot());
const base = client.snapshot(); // Capture when editing begins.
const edit = client.propose({ sheetId: "sales", row: 1, column: 2 }, 4, base);
const receipt = host.submit(authenticatedUser, edit);
if (client.receive(receipt) === "gap") {
  client.sync(host.snapshot());
  client.receive(receipt);
}
```

The example calls the host directly. A WebSocket or WebRTC adapter can send the proposal to the same authority, broadcast accepted receipts to authorized readers and return other receipts privately. Keep transport and identity outside the workbook. The authority binds each session to a monotonically increasing sequence. Use a fresh session per independent writer. Reuse an existing one only when recovering its sequence and pending intent.

The authority checks the current revision, typed original value, write policy and workbook rules. A blank is represented by null on the wire. Formula cells are protected. A pending edit stays outside accepted cells. Retry the identical message after a lost response. The last 128 receipts support exact replies. Older retries return expired and require reconciliation. After a rejection, inspect the current snapshot before calling `resolve("theirs")` or submitting the result of `resolve("mine")` if present.

This slice covers one literal edit per client at a time. Room state and receipts live in memory. Presence goes over a separate ephemeral channel scoped to the current document revision. Shared paste, structural changes and connected workbook history are unavailable.

## Recover a disconnected participant

Choose **Open guest window**. Keep the host page open. Disconnect the guest, save a new value for C2, change Sam’s C2 in the host and reload the guest. The guest should still have its pending value. Reconnect to compare the values and choose which one to keep. Try **Undo my edit** and **Block guest edits**.

This demo uses two same-origin browsing contexts. The opener checks window identity and origin, owns the in-memory authority and binds the guest session. The guest stores a checkpoint, unfinished draft and `replica.save()` in its own session storage. Reloading the guest is supported. Closing, reloading or resetting the host ends the room. A guest may detect a host reload only after a request times out. Clearing storage or closing the guest can discard pending edits. Do not copy the demo storage policy for sensitive workbooks.

To restore a replica, pass the saved state as the fourth argument to `createReplica` with the same room and authenticated session. Save the updated state durably before sending an edit. On reconnect, sync a checkpoint and retry the exact pending proposal. Check the same document, epoch and engine settings. Recover manually on a mismatch. A dropped response can be replayed without applying a second write.

Submit `replica.undo()` through the same authority as a new checked proposal. It reverses only that session’s latest accepted change. A later write to the same cell blocks undo even if the value eventually matches. Changes to other cells remain intact.

**Measure replay** applies 500 accepted messages and 100 delayed duplicates to a restored replica, verifies one stale conflict and checks the resulting value, revision and complete workbook against the authority. Timing excludes message creation, transport and rendering.

## Review a shared correction

The Sales assistant demonstrates host-side review without sending data to an external service. It can propose a whole number for Sales C2. Preview 4, then let Sam enter 6. Approval rejects the stale proposal. Preview 4 again, approve and refresh both reports. E2 should be $18 and the grand total $49.50. Try blocking the assistant between preview and approval.

The host validates the proposal through an isolated agent writer and submits the reviewed literal through the same authority as a human edit. Each pane recalculates its accepted snapshot locally. The example exports only when both displayed reports and the authority agree on a revision and neither pane has an unfinished edit. The filename records that revision. Disconnected guest drafts are private and excluded from the accepted report. Sorting and resizing a pane leave source coordinates unchanged.
