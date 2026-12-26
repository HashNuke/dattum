import { useLayoutEffect, useState, useSyncExternalStore } from "react";
import { guestSession } from "./guest-session";
export function Guest({ session }: { session: string }) {
  const [client, set] = useState<ReturnType<typeof guestSession>>();
  useLayoutEffect(() => {
    const c = guestSession(session);
    set(c);
    return c.dispose;
  }, [session]);
  return client ? <GuestEditor client={client} /> : null;
}
function GuestEditor({ client }: { client: ReturnType<typeof guestSession> }) {
  const {
    status,
    ended,
    text,
    offline,
    error,
    reason,
    current,
    pending,
    revision,
    canUndo,
  } = useSyncExternalStore(client.subscribe, client.getSnapshot);

  return (
    <div className="presence">
      <div className="bar">
        <h1>Guest · East Tea</h1>
        <span>{offline ? "Offline" : status}</span>
        <button disabled={ended} onClick={client.toggle}>
          {offline ? "Reconnect" : "Disconnect"}
        </button>
      </div>
      <p>
        Keep the original sales window open. Pending edits survive a reload in
        this window.
      </p>
      {current !== undefined && (
        <>
          <div className="agent-actions">
            <strong>Current C2 · {current}</strong>
            <span>Revision {revision}</span>
          </div>
          <form
            className="agent-actions"
            onSubmit={(e) => {
              e.preventDefault();
              if (!pending) client.submit();
            }}
          >
            <label>
              New units{" "}
              <input
                disabled={ended || !!pending}
                value={text}
                onChange={(e) => client.change(e.target.value)}
              />
            </label>
            <button disabled={ended || !!pending}>Save C2</button>
            <button
              type="button"
              disabled={ended || !!pending || !!text || !canUndo}
              onClick={client.undo}
            >
              Undo my edit
            </button>
          </form>
        </>
      )}
      {pending && (
        <div className="agent-actions" role="status">
          {reason ? (
            <>
              <span>
                {reason === "denied"
                  ? "Write denied"
                  : reason === "expired"
                    ? "Receipt expired"
                    : pending.undoOf
                      ? "Cannot undo a changed cell"
                      : "Conflict at C2 · yours " +
                        pending.value +
                        " · current " +
                        current}
              </span>
              {reason !== "conflict" && (
                <span>Pending C2 · {pending.value}</span>
              )}
              {!pending.undoOf && (
                <button onClick={() => client.resolve("mine")}>
                  Keep mine
                </button>
              )}
              <button onClick={() => client.resolve("theirs")}>
                Use current
              </button>
            </>
          ) : (
            <span>Pending C2 · {pending.value}</span>
          )}
        </div>
      )}
      {error && <p role="alert">{error}</p>}
      {!ended && !offline && (
        <button onClick={client.retry}>Retry connection</button>
      )}
    </div>
  );
}
