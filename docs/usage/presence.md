# Share selections

Open **Presence** and drag from B2 to C3 in Ari’s pane. Jo sees a line
under those cells and a label with the range. Simulate Lee to see overlap
at B2 and expiry after about three seconds. Selecting any part of column E
clears the shared range. Disconnect and reconnect to try a fresh session.

The example uses two independent editors and an in-memory transport.
It shares selections only. Edits, drafts, undo and copy stay local.

## Connect a host transport

Pass an adapter with subscribe, connect, send and disconnect methods.
Subscribe returns a cleanup function. The adapter queues sends synchronously,
handles network failures and delivers authenticated messages to its listener.
The host supplies the channel, for example over WebSocket or WebRTC. Bind
each channel to one document. Authenticate identities, enforce permissions and
rate limits at the host, and allocate a unique session ID for every connection.

```js
import { connectPresence } from "@dattum/core";

const peers = connectPresence(
  adapter,
  { participant: "Jo", session: sessionId },
  (selection) =>
    "sheetId" in selection &&
    selection.sheetId === "inventory" &&
    Math.max(selection.anchor.column, selection.extent.column) < 4,
);
const stop = peers.subscribe(() => paintSelections(peers.getSnapshot()));
paintSelections(peers.getSnapshot());
const { sheetId, selection, extent } = presenter.getSnapshot();
peers.publish({ sheetId, anchor: selection, extent });

// During teardown
stop();
peers.dispose();
```

Publish on selection changes, including sheet switches. Pass null to
clear. A record selection uses stable IDs and field keys, for example
`{ ids: ["p1", "p3"], fields: ["stock"] }`. Adapt the policy above for
records. The policy must synchronously return true for the entire selection.
Recreate the connection when permissions change. A local policy cannot
protect data already sent by a server.

Each update includes a rising sequence number. The default expiry is 15
seconds with heartbeats every five seconds. Expiry is checked on each tick.
A connection remembers up to 4,096 remote sessions including expired ones
for replay protection. Reconnect before exceeding that limit. IDs and fields
each have a limit of 4,096 entries per selection and each string is limited
to 512 UTF-16 code units. Use text rendering for remote labels.
