import { createDirtyTracker } from "./dirty.js";
import type { WorkbookEditor } from "./transactions.js";
import { createSpreadsheet, type Cell } from "./index.js";
import type { Participant } from "./presence.js";
import { ownWorkbook, readStoredCell, type Workbook } from "./workbook.js";

/** One ordered workbook stream. Change epoch after a host restart without receipts. */
export type WorkbookRoom = Readonly<{
  version: 1;
  document: string;
  epoch: string;
  engine: string;
}>;
/** The transport uses null for an absent cell, distinct from an empty string. */
export type SharedValue = string | boolean | number | null;
/** Fixed worksheet position. Structural operations cannot join this protocol. */
export type SharedCell = Readonly<Cell & { sheetId: string }>;
/** A single proposed literal, bound to its session sequence and previous value. */
export type SharedEdit = Readonly<{
  room: WorkbookRoom;
  actor: Participant;
  sequence: number;
  revision: number;
  cell: SharedCell;
  expected: SharedValue;
  value: SharedValue;
  /** Session sequence of a prior edit to reverse, if this is an undo. */
  undoOf?: number;
}>;
/** Only accepted receipts are broadcast. Rejections are private to the sender. */
export type EditReceipt = Readonly<{
  edit: SharedEdit;
  revision: number;
  status: "accepted" | "conflict" | "denied" | "invalid" | "expired";
}>;
/** Authoritative state for initial join or gap recovery. Deliver over a trusted channel. */
export type RoomSnapshot = Readonly<{ room: WorkbookRoom; workbook: Workbook }>;
function check(valid: unknown): asserts valid {
  if (!valid) throw Error("Invalid collaboration message");
}
function key(s: string) {
  return typeof s === "string" && s.length > 0 && s.length <= 256;
}
function valid(value: SharedValue) {
  return (
    value === null ||
    (typeof value === "string" && value.length <= 32767) ||
    typeof value === "boolean" ||
    Number.isFinite(value)
  );
}
function identity({ participant, session }: Participant) {
  check(key(participant) && key(session));
  return Object.freeze({ participant, session });
}
function channel({ version, document, epoch, engine }: WorkbookRoom) {
  check(version === 1 && key(document) && key(epoch) && key(engine));
  return Object.freeze({ version, document, epoch, engine });
}
function same(a: Participant, b: Participant) {
  return a.participant === b.participant && a.session === b.session;
}
function match(a: WorkbookRoom, b: WorkbookRoom) {
  if (
    a.version !== b.version ||
    a.document !== b.document ||
    a.engine !== b.engine ||
    a.epoch !== b.epoch
  )
    throw Error("Different workbook, epoch or engine settings");
}
function normalize(scope: WorkbookRoom, op: SharedEdit) {
  const {
    room,
    actor,
    sequence,
    revision,
    cell: { row, column, sheetId },
    expected,
    value,
    undoOf,
  } = op;
  match(scope, room);
  check(
    undoOf === undefined ||
      (Number.isSafeInteger(undoOf) && undoOf > 0 && undoOf < sequence),
  );
  check(
    Number.isSafeInteger(sequence) &&
      sequence > 0 &&
      Number.isSafeInteger(revision) &&
      revision >= 0 &&
      key(sheetId) &&
      Number.isInteger(row) &&
      row >= 0 &&
      row < 1048576 &&
      Number.isInteger(column) &&
      column >= 0 &&
      column < 16384 &&
      valid(expected) &&
      valid(value),
  );
  return Object.freeze({
    room: scope,
    actor: identity(actor),
    sequence,
    revision,
    cell: Object.freeze({ sheetId, row, column }),
    expected,
    value,
    ...(undoOf === undefined ? {} : { undoOf }),
  });
}
function previous(book: Workbook, cell: SharedCell) {
  const sheet = book.sheets.find((s) => s.id === cell.sheetId);
  check(sheet);
  const v = readStoredCell(sheet, cell);
  if (typeof v === "object") throw Error("Protected cell");
  return v ?? null;
}
function apply(editor: WorkbookEditor, edit: SharedEdit) {
  check(
    edit.value !== edit.expected &&
      previous(editor.getWorkbook(), edit.cell) === edit.expected,
  );
  return editor.apply(edit.revision, [
    { ...edit.cell, value: edit.value ?? undefined },
  ]);
}
// A version 1 peer could silently discard visibility. Check the owned
// snapshot so a structured clone and an in-realm workbook follow one rule.
function roomBook(workbook: Workbook) {
  const snapshot = ownWorkbook(workbook);
  check(
    !snapshot.sourceHiddenSheets &&
      snapshot.sheets.every((sheet) => sheet.visibility === undefined),
  );
  return snapshot;
}

/** Create an in-memory authority for one authorized workbook. Authenticate the
 * sender separately from the message and gate full-document reads in the host.
 * Version 1 requires all sheets visible and no imported hidden-sheet history.
 * Keep one authority per epoch. Submit synchronously, broadcast after return.
 */
export function createWorkbookAuthority(
  scope: WorkbookRoom,
  initial: Workbook,
  allow: (sender: Participant, edit: SharedEdit) => boolean,
) {
  const room = channel(scope),
    editor = createSpreadsheet({ workbook: roomBook(initial) });
  const dirty = createDirtyTracker(editor);
  const receipts = new Map<string, EditReceipt>(),
    high = new Map<string, number>();
  // Keep the latest accepted edit for each session. Invalidate the owner
  // on every write to that cell, even when a later value happens to match.
  const undoable = new Map<string, SharedEdit>(),
    owners = new Map<string, string>();
  let busy = false;
  return {
    /** Number of accepted cells changed from the initial workbook. */
    dirty: () => dirty.getSnapshot().count,
    /** Read the latest checkpoint. Only send to authorized readers. */
    snapshot(): RoomSnapshot {
      return Object.freeze({ room, workbook: editor.getWorkbook() });
    },
    /** Accept or reject once. An expired sequence requires checkpoint recovery. */
    submit(sender: Participant, request: SharedEdit): EditReceipt {
      if (busy) throw Error("Authority busy");
      busy = true;
      try {
        const edit = normalize(room, request);
        check(same(sender, edit.actor));
        const session = JSON.stringify(edit.actor),
          id = session + ":" + edit.sequence;
        const cached = receipts.get(id);
        if (cached) {
          check(JSON.stringify(cached.edit) === JSON.stringify(edit));
          return cached;
        }
        const last = high.get(session) ?? 0;
        if (edit.sequence <= last)
          return Object.freeze({
            edit,
            status: "expired",
            revision: editor.getChangeRevision(),
          });
        check(edit.sequence === last + 1);
        const undo = undoable.get(session),
          cellKey = JSON.stringify(edit.cell);
        let status: EditReceipt["status"] = "invalid";
        try {
          if (allow(edit.actor, edit) !== true) status = "denied";
          else if (
            (edit.undoOf !== undefined &&
              (!undo ||
                edit.undoOf !== undo.sequence ||
                cellKey !== JSON.stringify(undo.cell) ||
                edit.expected !== undo.value ||
                edit.value !== undo.expected)) ||
            editor.getChangeRevision() !== edit.revision ||
            previous(editor.getWorkbook(), edit.cell) !== edit.expected
          )
            status = "conflict";
          else {
            apply(editor, edit);
            if (undo) owners.delete(JSON.stringify(undo.cell));
            undoable.delete(session);
            const displaced = owners.get(cellKey);
            if (displaced) undoable.delete(displaced);
            owners.delete(cellKey);
            if (edit.undoOf === undefined) {
              owners.set(cellKey, session);
              undoable.set(session, edit);
            }
            status = "accepted";
          }
        } catch {
          status = "invalid";
        }
        const result = Object.freeze({
          edit,
          status,
          revision: editor.getChangeRevision(),
        });
        receipts.set(id, result);
        high.set(session, edit.sequence);
        if (receipts.size > 128) receipts.delete(receipts.keys().next().value!);
        return result;
      } finally {
        busy = false;
      }
    },
  };
}

/** Persist before sending, scoped to one authenticated user and document.
 * Use a trusted storage adapter. This contains literal cell contents.
 */
export type ReplicaState = Readonly<{
  room: WorkbookRoom;
  actor: Participant;
  sequence: number;
  revision: number;
  pending?: SharedEdit;
  last?: SharedEdit;
}>;
/** Receive trusted authority messages. A draft stays separate from the local
 * accepted workbook until acknowledged. Join and recovery require all sheets visible. Only one proposal can be in flight.
 */
export function createReplica(
  scope: WorkbookRoom,
  owner: Participant,
  initial: RoomSnapshot,
  saved?: ReplicaState,
) {
  const room = channel(scope),
    actor = identity(owner);
  match(room, initial.room);
  let editor = createSpreadsheet({ workbook: roomBook(initial.workbook) }),
    sequence = 0,
    pending: SharedEdit | undefined,
    rejected = false;
  let last: SharedEdit | undefined;
  if (saved) {
    match(room, saved.room);
    check(
      same(actor, saved.actor) &&
        Number.isSafeInteger(saved.sequence) &&
        saved.sequence >= 0 &&
        Number.isSafeInteger(saved.revision) &&
        saved.revision >= 0 &&
        saved.revision <= editor.getChangeRevision(),
    );
    sequence = saved.sequence;
    if (saved.pending) {
      pending = normalize(room, saved.pending);
      check(
        same(actor, pending.actor) &&
          pending.sequence === sequence &&
          pending.revision <= saved.revision,
      );
    }
    if (saved.last) {
      last = normalize(room, saved.last);
      check(
        same(actor, last.actor) &&
          last.sequence <= sequence &&
          last.revision < saved.revision &&
          last.undoOf === undefined,
      );
    }
  }
  let proposing = false;
  function propose(
    cell: SharedCell,
    value: SharedValue,
    base = editor.getWorkbook(),
  ): SharedEdit {
    if (pending || proposing) throw Error("Finish the pending edit");
    proposing = true;
    try {
      cell = { sheetId: cell.sheetId, row: cell.row, column: cell.column };
      const book = roomBook(base),
        expected = previous(book, cell);
      check(expected !== value);
      pending = normalize(room, {
        room,
        actor,
        cell,
        value,
        expected,
        revision: book.revision,
        sequence: sequence + 1,
      });
      sequence++;
      return pending;
    } finally {
      proposing = false;
    }
  }
  return {
    /** Persist the session counter and unsent or unacknowledged proposal. Retry pending after joining. */
    save(): ReplicaState {
      return Object.freeze({
        room,
        actor,
        sequence,
        revision: editor.getChangeRevision(),
        pending,
        last,
      });
    },
    /** Propose a checked inverse of this session’s last accepted write. */
    undo(): SharedEdit {
      check(last && !pending && !proposing);
      const revision = editor.getChangeRevision();
      pending = normalize(room, {
        room,
        actor,
        sequence: sequence + 1,
        revision,
        cell: last.cell,
        expected: last.value,
        value: last.expected,
        undoOf: last.sequence,
      });
      sequence++;
      return pending;
    },
    /** Read accepted state. Local proposals are separate. */
    snapshot: () => editor.getWorkbook(),
    /** Read the unacknowledged or rejected intent. */
    pending: () => pending,
    /** Build against an all-visible snapshot from draft start, defaulting to current state. */
    propose,
    /** Replace a missed prefix without discarding the local proposal. */
    sync(checkpoint: RoomSnapshot) {
      match(room, checkpoint.room);
      const workbook = roomBook(checkpoint.workbook);
      check(workbook.revision >= editor.getChangeRevision());
      editor = createSpreadsheet({ workbook });
    },
    /** Return gap on a missed broadcast. Sync then redeliver the receipt. */
    receive(receipt: EditReceipt) {
      const edit = normalize(room, receipt.edit),
        { revision, status } = receipt,
        current = editor.getChangeRevision();
      check(
        Number.isSafeInteger(revision) &&
          revision >= 0 &&
          ["accepted", "conflict", "denied", "invalid", "expired"].includes(
            status,
          ),
      );
      const mine =
        pending &&
        same(actor, edit.actor) &&
        pending.sequence === edit.sequence;
      if (mine) check(JSON.stringify(edit) === JSON.stringify(pending));
      if (status !== "accepted") {
        if (!mine) return "duplicate";
        if (revision > current) return "gap";
        rejected = true;
        return status;
      }
      check(revision === edit.revision + 1);
      if (revision > current + 1) return "gap";
      if (revision > current) apply(editor, edit);
      if (mine) {
        last = edit.undoOf === undefined ? edit : undefined;
        pending = undefined;
        rejected = false;
      }
      return revision > current ? "applied" : "duplicate";
    },
    /** Explicitly discard a rejected draft or propose it against the latest value. */
    resolve(choice: "mine" | "theirs") {
      check(rejected && pending && (choice === "mine" || choice === "theirs"));
      const old = pending;
      if (old.undoOf !== undefined && choice === "mine")
        throw Error("Discard the rejected undo before retrying");
      if (choice === "mine") previous(editor.getWorkbook(), old.cell);
      pending = undefined;
      rejected = false;
      if (
        choice === "mine" &&
        previous(editor.getWorkbook(), old.cell) !== old.value
      )
        return propose(old.cell, old.value);
    },
  };
}
