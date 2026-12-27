import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  address,
  connectPresence,
  createWorkbookPresenter,
  selectionBand,
  type PresenceMessage,
  type PresenceSession,
  type WorkbookPresenter,
} from "@dattum/core";
import { WorksheetGrid } from "@dattum/react";
import { inventory } from "./inventory";

// An in-memory channel passes only presence packets between independent editors.
function room() {
  const listeners = new Set<(message: PresenceMessage) => void>();
  let sequence = 0;
  function send(message: PresenceMessage) {
    for (const receive of listeners) receive(message);
  }
  return {
    join(participant: string) {
      return connectPresence(
        {
          connect() {},
          disconnect() {},
          send,
          subscribe(fn) {
            listeners.add(fn);
            return () => listeners.delete(fn);
          },
        },
        { participant, session: String(++sequence) },
        (s) =>
          "sheetId" in s &&
          s.sheetId === "inventory" &&
          Math.max(s.anchor.column, s.extent.column) < 4,
        3000,
      );
    },
    simulate() {
      const point = { row: 1, column: 1 };
      send({
        participant: "Lee",
        session: "guest",
        sequence: ++sequence,
        selection: { sheetId: "inventory", anchor: point, extent: point },
      });
    },
  };
}
type Room = ReturnType<typeof room>;
function Overlay({
  session,
  host,
}: {
  session: PresenceSession;
  host: React.RefObject<HTMLDivElement | null>;
}) {
  const peers = useSyncExternalStore(session.subscribe, session.getSnapshot);
  const ranges = peers.flatMap(({ participant, selection: s }) =>
    s && "sheetId" in s
      ? [{ participant, band: selectionBand(s.anchor, s.extent) }]
      : [],
  );
  useLayoutEffect(() => {
    const root = host.current!;
    // Virtualized worksheets recycle td elements as the local window moves.
    function paint() {
      const cells = root.querySelectorAll<HTMLTableCellElement>("td");
      for (const cell of cells) {
        const names = ranges
          .filter(
            ({ band }) =>
              band.edges({
                row: Number(cell.dataset.row),
                column: Number(cell.dataset.column),
              }) !== undefined,
          )
          .map((r) => r.participant)
          .sort();
        if (names.length) cell.dataset.peers = names.join(", ");
        else delete cell.dataset.peers;
      }
    }
    const observer = new MutationObserver(paint);
    observer.observe(root, {
      childList: true,
      subtree: true,
      attributeFilter: ["data-row", "data-column"],
    });
    paint();
    return () => {
      observer.disconnect();
      for (const cell of root.querySelectorAll("td[data-peers]"))
        cell.removeAttribute("data-peers");
    };
  });
  return (
    <div className="peer-list">
      {ranges.length
        ? ranges.map(({ participant, band }) => (
            <span data-peers={participant} key={participant}>
              {participant} · {address(band.anchor)}–{address(band.extent)}
            </span>
          ))
        : "No shared selections"}
    </div>
  );
}
function Pane({ channel, name }: { channel: Room; name: string }) {
  const host = useRef<HTMLDivElement>(null);
  const [view, setView] = useState<WorkbookPresenter>();
  const [session, setSession] = useState<PresenceSession>();
  const [online, toggle] = useState(true);
  useLayoutEffect(() => {
    const p = createWorkbookPresenter(inventory());
    setView(p);
    return () => p.dispose();
  }, []);
  useLayoutEffect(() => {
    if (!online || !view) return;
    const s = channel.join(name);
    setSession(s);
    let last = "";
    function publish() {
      const { sheetId, selection: anchor, extent } = view!.getSnapshot();
      const key = address(anchor) + ":" + address(extent);
      if (key !== last) {
        last = key;
        s.publish({ sheetId, anchor, extent });
      }
    }
    const stop = view.subscribe(publish);
    publish();
    return () => {
      stop();
      s.dispose();
    };
  }, [view, channel, name, online]);
  return (
    <div data-pane={name} ref={host}>
      <div className="bar">
        <h2>{name}</h2>
        <button onClick={() => toggle(!online)}>
          {online ? "Disconnect" : "Reconnect"} {name}
        </button>
      </div>
      {online && session ? (
        <Overlay session={session} host={host} />
      ) : (
        <div className="peer-list">Offline</div>
      )}
      {view && <WorksheetGrid presenter={view} rows={5} columns={5} />}
    </div>
  );
}
export function Presence() {
  const [channel] = useState(room);
  return (
    <div className="presence">
      <div className="bar">
        <h1>Shared selections</h1>
        <button
          onMouseDown={(e) => e.preventDefault()}
          onClick={channel.simulate}
        >
          Simulate Lee
        </button>
      </div>
      <p>
        Drag in either sheet to share a range. Column E stays private. Lee
        appears at B2 for about three seconds.
      </p>
      <p>
        These two local workbooks share selections only. Edits stay in their own
        pane.
      </p>
      <div className="panes">
        <Pane channel={channel} name="Jo" />
        <Pane channel={channel} name="Ari" />
      </div>
    </div>
  );
}
