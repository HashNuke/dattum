import { Guest } from "./Guest";
import { replay } from "./guest-session";
import { useLayoutEffect, useState, useSyncExternalStore } from "react";
import { address, readStoredCell } from "@dattam/core";
import { sharedRoom, type SharedRoom, amount } from "./shared-room";

export function Collaboration() {
  const session = new URLSearchParams(location.search).get("guest");
  return session ? <Guest session={session} /> : <Host />;
}
function Host() {
  const [model, set] = useState<SharedRoom>(),
    [generation, reset] = useState(0);
  useLayoutEffect(() => {
    const m = sharedRoom();
    set(m);
    return m.dispose;
  }, [generation]);
  return model ? (
    <Workspace
      key={generation}
      model={model}
      reset={() => reset((n) => n + 1)}
    />
  ) : null;
}
function Workspace({ model, reset }: { model: SharedRoom; reset: () => void }) {
  const [time, result] = useState("");
  const { clients, blocked, paused, count, dirty, last } = useSyncExternalStore(
    model.subscribe,
    model.getSnapshot,
  );
  return (
    <div className="presence">
      <div className="bar">
        <h1>Shared sales</h1>
        <button onClick={reset}>Reset</button>
      </div>
      <p>
        Double-click Units to edit. Pause deliveries to try competing changes
        from both people.
      </p>
      <div className="agent-actions">
        <button onClick={model.openGuest}>Open guest window</button>
        <button onClick={model.block}>
          {blocked ? "Allow guest edits" : "Block guest edits"}
        </button>
        <button onClick={model.toggle}>
          {paused ? "Resume deliveries" : "Pause deliveries"}
        </button>
        <button disabled={!count} onClick={model.reverse}>
          Deliver newest first
        </button>
        <button disabled={!last} onClick={model.repeat}>
          Repeat last delivery
        </button>
        <span>
          {count} queued · {dirty} changed cells
        </span>
      </div>
      <div className="panes shared-sales">
        {clients.map((client, i) => (
          <Pane key={client.name} model={model} i={i} />
        ))}
      </div>
      <div className="agent-actions">
        <button onClick={() => result(replay())}>Measure replay</button>
        <output>{time}</output>
      </div>
    </div>
  );
}
function Pane({ model, i }: { model: SharedRoom; i: number }) {
  const { name, book, pending, draft, reason, presence, selected } =
    useSyncExternalStore(model.subscribe, model.getSnapshot).clients[i];
  const peers = useSyncExternalStore(presence.subscribe, presence.getSnapshot);
  const peer = peers[0],
    point =
      peer?.selection && "sheetId" in peer.selection
        ? peer.selection.anchor
        : undefined;
  return (
    <div role="region" aria-label={name}>
      <div className="bar">
        <h2>{name}</h2>
        <span>Revision {book.revision}</span>
      </div>
      <div className="peer-list">
        {point && (
          <span>
            {peer.participant} selected {address(point)}
          </span>
        )}
      </div>
      <table className="dattam">
        <thead>
          <tr>
            {["", "Region", "Product", "Units"].map((k) => (
              <th key={k}>{k}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {[1, 2, 3, 4].map((row) => (
            <tr key={row}>
              <th>{row + 1}</th>
              {[0, 1].map((column) => (
                <td key={column}>
                  {String(readStoredCell(book.sheets[0], { row, column }))}
                </td>
              ))}
              <td
                aria-selected={row === selected}
                data-peers={point?.row === row ? peer.participant : undefined}
              >
                {draft?.row === row ? (
                  <input
                    aria-label={"Edit C" + (row + 1)}
                    autoFocus
                    onFocus={(e) => e.target.select()}
                    value={draft.text}
                    onChange={(e) => model.change(i, e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter") model.commit(i);
                      if (e.key === "Escape") model.cancel(i);
                    }}
                  />
                ) : (
                  <button
                    aria-label={"C" + (row + 1)}
                    onClick={() => model.select(i, row)}
                    onDoubleClick={() => model.begin(i, row)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" || e.key === "F2")
                        model.begin(i, row);
                    }}
                  >
                    {amount(book, row)}
                  </button>
                )}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
      <div className="agent-actions" role="status">
        {pending ? (
          reason ? (
            <>
              <span>
                Conflict at {address(pending.cell)} · yours {pending.value} ·
                current {amount(book, pending.cell.row)}
              </span>
              <button onClick={() => model.resolve(i, "mine")}>
                Keep mine
              </button>
              <button onClick={() => model.resolve(i, "theirs")}>
                Use current
              </button>
            </>
          ) : (
            <span>
              Pending {address(pending.cell)} · {pending.value}
            </span>
          )
        ) : (
          reason
        )}
      </div>
    </div>
  );
}
