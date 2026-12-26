import {
  createReplica,
  createWorkbookAuthority,
  type EditReceipt,
  type RoomSnapshot,
  type ReplicaState,
} from "@dattam/core";
import { amount, room, salesBook, units, guestActor } from "./shared-room";

type Reply = {
  ended?: boolean;
  session: string;
  checkpoint: RoomSnapshot;
  receipt?: EditReceipt;
};
type Saved = {
  session: string;
  offline: boolean;
  ended?: boolean;
  checkpoint: RoomSnapshot;
  state: ReplicaState;
  draft?: { text: string; base: RoomSnapshot["workbook"] };
};
/** Example transport for one trusted same-origin guest. The opening page owns ordering. */
export function guestSession(session: string) {
  const key = "dattam-demo:" + session;
  let replica: ReturnType<typeof createReplica> | undefined;
  let draft: Saved["draft"];
  let ended = false,
    timer: number | undefined;
  let offline = false,
    reason = "",
    error = "",
    status = "Connecting",
    persisted = true;
  const listeners = new Set<() => void>();
  const actor = guestActor(session);
  function snapshot() {
    const book = replica?.snapshot(),
      pending = replica?.pending();
    return {
      offline,
      ended,
      text: draft?.text ?? "",
      status,
      reason,
      error,
      pending,
      canUndo: !!replica?.save().last,
      current: book && amount(book, 1),
      revision: book?.revision,
    };
  }
  let state = snapshot();
  function update() {
    if (replica) {
      const value: Saved = {
        session,
        offline,
        ended,
        checkpoint: { room, workbook: replica.snapshot() },
        state: replica.save(),
        draft,
      };
      try {
        sessionStorage.setItem(key, JSON.stringify(value));
        persisted = true;
      } catch {
        persisted = false;
        error = "Storage unavailable. Keep this window open and retry.";
      }
    }
    state = snapshot();
    for (const f of listeners) f();
  }
  function end() {
    window.clearTimeout(timer);
    ended = true;
    reason = "";
    offline = false;
    status = "Session ended";
    error =
      "The host closed or reset the room. Keep this window open to copy any unsaved value.";
    update();
  }
  function send() {
    if (ended) return;
    window.clearTimeout(timer);
    update();
    if (!persisted || offline) return;
    if (!window.opener || window.opener.closed) {
      end();
      return;
    }
    timer = window.setTimeout(() => {
      status = "No response";
      error = "Host unavailable or delivery paused. Retry when ready.";
      update();
    }, 2500);
    window.opener.postMessage(
      { kind: "dattam-sales", session, edit: replica?.pending() },
      location.origin,
    );
  }
  function receive(e: MessageEvent<Reply>) {
    if (
      !window.opener ||
      e.origin !== location.origin ||
      e.source !== window.opener ||
      e.data?.session !== session ||
      ended
    )
      return;
    if (e.data.ended) return end();
    if (offline) return;
    window.clearTimeout(timer);
    error = "";
    const { checkpoint, receipt } = e.data;
    try {
      if (!replica) replica = createReplica(room, actor, checkpoint);
      else if (checkpoint.workbook.revision >= replica.snapshot().revision)
        replica.sync(checkpoint);
      status = "Connected";
      if (receipt) {
        const result = replica.receive(receipt);
        if (result !== "duplicate" || !replica.pending())
          reason = result === "duplicate" || result === "applied" ? "" : result;
      }
    } catch {
      error = "Session mismatch. Keep this window open to recover changes.";
    }
    update();
  }
  window.addEventListener("message", receive);
  try {
    const raw = sessionStorage.getItem(key);
    if (raw) {
      const saved: Saved = JSON.parse(raw);
      replica = createReplica(room, actor, saved.checkpoint, saved.state);
      offline = saved.offline;
      draft = saved.draft;
      if (saved.ended) end();
    }
    send();
  } catch {
    error = "Cannot restore this session. Open a new guest window.";
    update();
  }
  return {
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    change(text: string) {
      if (!replica || replica.pending()) return;
      draft = text
        ? { text, base: draft?.base ?? replica.snapshot() }
        : undefined;
      error = "";
      update();
    },
    submit() {
      const text = draft?.text ?? "";
      const value = Number(text);
      if (
        !replica ||
        !text.trim() ||
        !Number.isInteger(value) ||
        value < 0 ||
        value > 9999 ||
        !draft ||
        value === amount(draft.base, 1)
      ) {
        error = "Enter a different whole number from 0 to 9999";
        update();
        return false;
      }
      error = "";
      replica.propose(units(1), value, draft.base);
      draft = undefined;
      send();
      return true;
    },
    toggle() {
      offline = !offline;
      reason = "";
      error = "";
      status = "Connecting";
      send();
    },
    retry() {
      error = "";
      send();
    },
    undo() {
      replica!.undo();
      send();
    },
    resolve(choice: "mine" | "theirs") {
      replica!.resolve(choice);
      reason = "";
      send();
    },
    dispose() {
      window.clearTimeout(timer);
      window.removeEventListener("message", receive);
      listeners.clear();
    },
  };
}

/** Measure application of accepted operations separately from fixture creation. */
export function replay() {
  const start = salesBook(),
    authority = createWorkbookAuthority(room, start, () => true),
    actor = guestActor("benchmark");
  const client = createReplica(room, actor, authority.snapshot());
  const edits: EditReceipt[] = [];
  for (let i = 1; i <= 500; i++) {
    const receipt = authority.submit(actor, client.propose(units(1), i + 2));
    client.receive(receipt);
    edits.push(receipt);
  }
  const owner = guestActor("peer"),
    checkpoint = { room, workbook: start };
  const offline = createReplica(room, owner, checkpoint);
  offline.propose(units(1), 15);
  const peer = createReplica(
    room,
    owner,
    checkpoint,
    structuredClone(offline.save()),
  );
  const delayed = edits.filter((_, i) => i % 5 === 0).reverse();
  let duplicates = 0;
  const rejection = authority.submit(owner, peer.pending()!);
  const then = performance.now();
  for (const r of edits) peer.receive(r);
  for (const r of delayed) if (peer.receive(r) === "duplicate") duplicates++;
  const conflict = peer.receive(rejection);
  const ms = performance.now() - then;
  if (
    duplicates !== 100 ||
    conflict !== "conflict" ||
    peer.pending()?.value !== 15 ||
    amount(peer.snapshot(), 1) !== 502 ||
    peer.snapshot().revision !== start.revision + 500 ||
    JSON.stringify(peer.snapshot()) !==
      JSON.stringify(authority.snapshot().workbook)
  )
    throw Error("Replay mismatch");
  return (
    "sync.replay · 500 accepted edits · 100 duplicates · 1 conflict · " +
    ms.toFixed(1) +
    " ms · matching snapshots"
  );
}
