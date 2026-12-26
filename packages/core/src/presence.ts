import type { Cell } from "./index.js";

/** A host-authenticated identity. Use a fresh session for every connection. */
export type Participant = Readonly<{ participant: string; session: string }>;
/** Source coordinates or a set of stable record keys, independent of view order. */
export type PresenceSelection =
  | Readonly<{ sheetId: string; anchor: Cell; extent: Cell }>
  | Readonly<{ ids: readonly string[]; fields: readonly string[] }>;
/** Transient selection update. Null clears the previous selection. */
export type PresenceMessage = Participant &
  Readonly<{ sequence: number; selection: PresenceSelection | null }>;
/** Host-owned connection. Subscribe before connect to receive the initial peer list.
 * Queue outbound packets synchronously and handle transport errors in the host.
 */
export interface PresenceAdapter {
  /** Begin receiving updates. */
  connect(): void;
  /** Queue an ephemeral selection update. */
  send(message: PresenceMessage): void;
  /** Register a receiver and return cleanup. */
  subscribe(listener: (message: PresenceMessage) => void): () => void;
  /** Release the connection. */
  disconnect(): void;
}
function key(x: string) {
  return typeof x === "string" && x.length > 0 && x.length <= 512;
}
function valid(cell: Cell) {
  return (
    cell &&
    Number.isSafeInteger(cell.row) &&
    cell.row >= 0 &&
    Number.isSafeInteger(cell.column) &&
    cell.column >= 0
  );
}
function keys(a: readonly string[]) {
  return (
    Array.isArray(a) &&
    a.length > 0 &&
    a.length <= 4096 &&
    Array.from(a).every(key)
  );
}
// Whitelist the wire shape in both directions. Never spread a host's editor state.
function copy(s: PresenceSelection | null): PresenceSelection | null {
  if (!s || typeof s !== "object") return null;
  if ("sheetId" in s) {
    const { sheetId, anchor, extent } = s;
    const point = ({ row, column }: Cell) => Object.freeze({ row, column });
    return key(sheetId) && valid(anchor) && valid(extent)
      ? Object.freeze({ sheetId, anchor: point(anchor), extent: point(extent) })
      : null;
  }
  return keys(s.ids) && keys(s.fields)
    ? Object.freeze({
        ids: Object.freeze([...s.ids]),
        fields: Object.freeze([...s.fields]),
      })
    : null;
}
/** Connect an optional, selection-only store. The host scopes one channel to one
 * document and authenticates senders. Deny a whole selection if any field is private.
 * Policy runs for outbound heartbeats and inbound updates. Dispose on permission changes.
 */
export function connectPresence(
  adapter: PresenceAdapter,
  identity: Participant,
  allow: (selection: PresenceSelection, owner: Participant) => boolean,
  ttlMs = 15000,
) {
  const { participant, session } = identity;
  if (
    !key(participant) ||
    !key(session) ||
    !Number.isInteger(ttlMs) ||
    ttlMs < 300 ||
    ttlMs > 3600000
  )
    throw RangeError("Invalid presence session");
  const local = Object.freeze({ participant, session });
  let disposed = false,
    sequence = 0,
    current: PresenceSelection | null = null;
  const listeners = new Set<() => void>();
  const peers = new Map<
    string,
    { message: PresenceMessage; expires: number }
  >();
  const seen = new Map<string, number>();
  let snapshot: readonly PresenceMessage[] = Object.freeze([]);
  function refresh() {
    snapshot = Object.freeze(Array.from(peers.values(), (p) => p.message));
    for (const listener of [...listeners]) listener();
  }
  function filter(input: PresenceSelection | null, owner: Participant) {
    const selection = copy(input);
    if (!selection) return null;
    try {
      const permitted: unknown = allow(selection, owner);
      if (permitted === true) return selection;
      if (typeof permitted === "object" && permitted)
        void Promise.resolve(permitted).catch(() => undefined);
    } catch {
      // Policy failures revoke any previous selection.
    }
    return null;
  }
  function receive(packet: PresenceMessage) {
    if (disposed || !packet) return;
    const { participant, session: id, sequence: n } = packet;
    if (
      id === session ||
      !key(id) ||
      !key(participant) ||
      !Number.isSafeInteger(n) ||
      n < 1 ||
      n <= (seen.get(id) ?? 0)
    )
      return;
    // Bound replay protection even when many short-lived sessions join.
    if (!seen.has(id) && seen.size >= 4096) return;
    seen.set(id, n);
    const owner = Object.freeze({ participant, session: id });
    const selection = filter(packet.selection, owner);
    if (!selection) {
      if (peers.delete(id)) refresh();
      return;
    }
    peers.set(id, {
      message: Object.freeze({ ...owner, sequence: n, selection }),
      expires: Date.now() + ttlMs,
    });
    refresh();
  }
  function send() {
    adapter.send(
      Object.freeze({ ...local, sequence: ++sequence, selection: current }),
    );
  }
  const stop = adapter.subscribe(receive);
  try {
    adapter.connect();
  } catch (error) {
    disposed = true;
    stop();
    adapter.disconnect();
    throw error;
  }
  const timer = setInterval(
    () => {
      let changed = false;
      for (const [id, p] of peers)
        if (p.expires <= Date.now()) {
          peers.delete(id);
          changed = true;
        }
      if (changed) refresh();
      if (!disposed && current) {
        current = filter(current, local);
        send();
      }
    },
    Math.floor(ttlMs / 3),
  );
  return {
    /** Announce the local selection, or clear it. */
    publish(selection: PresenceSelection | null) {
      if (disposed) return;
      current = filter(selection, local);
      send();
    },
    /** Stable snapshot suitable for external store subscriptions. */
    getSnapshot: () => snapshot,
    /** Observe peer changes independently of the editor. */
    subscribe(listener: () => void) {
      if (!disposed) listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    /** Clear local presence and release all listeners, timers and transport resources. */
    dispose() {
      if (disposed) return;
      disposed = true;
      clearInterval(timer);
      listeners.clear();
      peers.clear();
      seen.clear();
      snapshot = Object.freeze([]);
      current = null;
      try {
        send();
      } finally {
        try {
          stop();
        } finally {
          adapter.disconnect();
        }
      }
    },
  };
}
/** Lifetime of one host presence connection. */
export type PresenceSession = ReturnType<typeof connectPresence>;
