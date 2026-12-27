import type { CellChange, CellWrite } from "./transactions.js";

/** A local scalar transaction. Use explicit undefined to match or write a blank. */
export type TransactionRequest = Readonly<{
  version: 1;
  transactionId: string;
  baseRevision: number;
  operations: readonly (CellWrite &
    Readonly<{ kind: "setCell"; expected: CellWrite["value"] }>)[];
}>;
/** A rejected operation, or an envelope error when operationIndex is absent. */
export type Diagnostic = Readonly<{
  code: string;
  message: string;
  operationIndex?: number;
  field: string;
}>;
/** An immutable, bounded preview. The opaque handle belongs to the originating editor. */
export type TransactionPreview =
  | Readonly<{
      ok: true;
      previewId: symbol;
      changes: readonly CellChange[];
      receipt?: TransactionReceipt;
    }>
  | Readonly<{ ok: false; error: Diagnostic }>;
/** The original result of an accepted transaction, including no-op receipts. */
export type TransactionReceipt = Readonly<{
  transactionId: string;
  revision: number;
  affected: readonly Omit<CellWrite, "value">[];
}>;
/** Local previews are limited to 10,000 writes. Handles cannot be serialized. Preview and receipt caches each retain at most 8,388,608 UTF-16 code units of serialized intent, evicting oldest first. */
export interface Transactions {
  /** Prepare a batch without publishing. At most 16 live requests per editor, oldest expires first. */
  preview(request: TransactionRequest): TransactionPreview;
  /** Revalidate a live proposal. Repeating an accepted ID returns its original receipt while retained (128 most recent).
   * @throws Error on an expired, stale or blocked proposal.
   */
  commit(previewId: symbol): TransactionReceipt;
  /** Release an uncommitted proposal. Safe to repeat. */
  cancelPreview(previewId: symbol): void;
}

export class Rejection extends Error {
  constructor(readonly diagnostic: Diagnostic) {
    super(diagnostic.message);
  }
}
export function fail(
  code: string,
  field: string,
  message: string,
  operationIndex?: number,
): never {
  throw new Rejection({ code, field, message, operationIndex });
}
function scalar(v: unknown) {
  return (
    v === undefined ||
    typeof v === "string" ||
    typeof v === "boolean" ||
    Number.isFinite(v)
  );
}
function capture(request: TransactionRequest) {
  const { transactionId, baseRevision, operations, version } = request;
  if (
    version !== 1 ||
    typeof transactionId !== "string" ||
    !transactionId.trim() ||
    transactionId.length > 128 ||
    !Number.isSafeInteger(baseRevision) ||
    baseRevision < 0 ||
    !Array.isArray(operations)
  )
    fail("invalid", "request", "Invalid transaction");
  const size = operations.length;
  if (!size || size > 10000)
    fail("tooLarge", "operations", "Expected 1 to 10000 operations");
  const writes: TransactionRequest["operations"][number][] = [];
  let units = 0;
  for (let i = 0; i < size; i++) {
    const op = operations[i];
    if (
      !op ||
      op.kind !== "setCell" ||
      !Object.hasOwn(op, "expected") ||
      !Object.hasOwn(op, "value")
    )
      fail(
        "invalid",
        "operations",
        "Expected setCell with expected and value",
        i,
      );
    const { row, column, sheetId, expected, value } = op;
    if (
      typeof sheetId !== "string" ||
      !Number.isInteger(row) ||
      !Number.isInteger(column)
    )
      fail("bounds", "position", "Invalid target", i);
    if (!scalar(expected))
      fail("type", "expected", "Invalid expected scalar", i);
    if (!scalar(value)) fail("type", "value", "Invalid scalar", i);
    units +=
      sheetId.length +
      (typeof expected === "string" ? expected.length : 0) +
      (typeof value === "string" ? value.length : 0);
    if (units > 4 * 1024 * 1024)
      fail("tooLarge", "operations", "Transaction text limit exceeded", i);
    writes.push(
      Object.freeze({ kind: "setCell", row, column, sheetId, expected, value }),
    );
  }
  // Fixed field order, finite scalars and explicit blank fields make this representation unambiguous.
  const intent = JSON.stringify([baseRevision, writes]);
  if (intent.length > budget)
    fail("tooLarge", "operations", "Encoded transaction too large");
  return { transactionId, baseRevision, writes, intent };
}

type Plan = ReturnType<typeof capture> & {
  previewId: symbol;
};
type Accepted = {
  intent: string;
  previewId: symbol;
  receipt: TransactionReceipt;
};
const budget = 8 * 1024 * 1024;
function remember<T extends { intent: string }>(
  map: Map<string, T>,
  id: string,
  item: T,
  max: number,
) {
  map.set(id, item);
  let size = 0;
  for (const entry of map.values()) size += entry.intent.length;
  for (const [key, entry] of map) {
    if (map.size <= max && size <= budget) break;
    map.delete(key);
    size -= entry.intent.length;
  }
}
export function localTransactions(
  guard: () => void,
  prepare: (
    revision: number,
    writes: readonly CellWrite[],
  ) => readonly CellChange[],
  publish: (
    batch: readonly CellChange[],
    accept: (revision: number) => void,
    transactionId: string,
  ) => void,
): Transactions {
  const pending = new Map<string, Plan>();
  const accepted = new Map<string, Accepted>();
  return {
    preview(request) {
      guard();
      try {
        const input = capture(request);
        const { transactionId, baseRevision, writes, intent } = input;
        const saved = accepted.get(transactionId),
          open = pending.get(transactionId);
        const previous = saved ?? open;
        if (previous && previous.intent !== intent)
          fail(
            "conflict",
            "transactionId",
            "Transaction ID reused with different intent",
          );
        if (saved)
          return Object.freeze({
            ok: true,
            previewId: saved.previewId,
            changes: Object.freeze([]),
            receipt: saved.receipt,
          });
        const changes = prepare(baseRevision, writes);
        const previewId = open?.previewId ?? Symbol(transactionId);
        remember(pending, transactionId, { ...input, previewId }, 16);
        return Object.freeze({ ok: true, changes, previewId });
      } catch (error) {
        return {
          ok: false,
          error:
            error instanceof Rejection
              ? error.diagnostic
              : {
                  code: "invalid",
                  field: "request",
                  message:
                    error instanceof Error ? error.message : "Invalid request",
                },
        };
      }
    },
    cancelPreview(token) {
      guard();
      for (const [id, p] of pending)
        if (p.previewId === token) pending.delete(id);
    },
    commit(previewId) {
      guard();
      for (const p of accepted.values())
        if (p.previewId === previewId) return p.receipt;
      const plan = [...pending.values()].find((p) => p.previewId === previewId);
      if (!plan) throw Error("Unknown or expired preview");
      const { transactionId, intent, baseRevision, writes } = plan;
      const batch = prepare(baseRevision, writes);
      const affected = Object.freeze(
        batch.map(({ row, column, sheetId }) =>
          Object.freeze({ sheetId, row, column }),
        ),
      );
      let receipt!: TransactionReceipt;
      // Record acceptance before notifying observers, including for no-ops.
      publish(
        batch,
        (revision) => {
          receipt = Object.freeze({ transactionId, revision, affected });
          pending.delete(transactionId);
          remember(
            accepted,
            transactionId,
            { intent, previewId, receipt },
            128,
          );
        },
        transactionId,
      );
      return receipt;
    },
  };
}
