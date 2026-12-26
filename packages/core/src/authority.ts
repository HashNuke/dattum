import { createDirtyTracker } from "./dirty.js";
import type { WorkbookEditor } from "./transactions.js";
import { createSpreadsheet, type Cell } from "./index.js";
import type { Participant } from "./presence.js";
import { readStoredCell, type Workbook } from "./workbook.js";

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
  } = op;
  match(scope, room);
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
/** Create an in-memory authority for one authorized workbook. Authenticate the
 * sender separately from the message and gate full-document reads in the host.
 * Keep one authority per epoch. Submit synchronously, broadcast after return.
 */
export function createWorkbookAuthority(
  scope: WorkbookRoom,
  initial: Workbook,
  allow: (sender: Participant, edit: SharedEdit) => boolean,
) {
  const room = channel(scope),
    editor = createSpreadsheet({ workbook: initial });
  const dirty = createDirtyTracker(editor);
  const receipts = new Map<string, EditReceipt>(),
    high = new Map<string, number>();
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
        let status: EditReceipt["status"] = "invalid";
        try {
          if (allow(edit.actor, edit) !== true) status = "denied";
          else if (
            editor.getChangeRevision() !== edit.revision ||
            previous(editor.getWorkbook(), edit.cell) !== edit.expected
          )
            status = "conflict";
          else {
            apply(editor, edit);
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

/** Receive trusted authority messages. A draft stays separate from the local
 * accepted workbook until acknowledged. Only one proposal can be in flight.
 */
export function createReplica(
  scope: WorkbookRoom,
  owner: Participant,
  initial: RoomSnapshot,
) {
  const room = channel(scope),
    actor = identity(owner);
  match(room, initial.room);
  let editor = createSpreadsheet({ workbook: initial.workbook }),
    sequence = 0,
    pending: SharedEdit | undefined,
    rejected = false;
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
      const book = base,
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
    /** Read accepted state. Local proposals are separate. */
    snapshot: () => editor.getWorkbook(),
    /** Read the unacknowledged or rejected intent. */
    pending: () => pending,
    /** Build against the snapshot from draft start, defaulting to current state. */
    propose,
    /** Replace a missed prefix without discarding the local proposal. */
    sync(checkpoint: RoomSnapshot) {
      match(room, checkpoint.room);
      check(checkpoint.workbook.revision >= editor.getChangeRevision());
      editor = createSpreadsheet({ workbook: checkpoint.workbook });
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
        pending = undefined;
        rejected = false;
      }
      return revision > current ? "applied" : "duplicate";
    },
    /** Explicitly discard a rejected draft or propose it against the latest value. */
    resolve(choice: "mine" | "theirs") {
      check(rejected && pending && (choice === "mine" || choice === "theirs"));
      const old = pending;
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
