import { binding, type AgentTable, type AgentLiteral } from "./agent-reader.js";
import type { WorkbookEditor } from "./transactions.js";
import type { RecordSession } from "./strict-grid.js";
import { issue } from "./schema.js";
import { readStoredCell } from "./workbook.js";

/** A source row number for a bound sheet, or a stable ID for strict records. Null means blank in a worksheet. */
export type Correction<R extends string | number> = Readonly<{
  row: R;
  field: string;
  expected: AgentLiteral;
  value: AgentLiteral;
}>;
/** A single reviewed batch with an idempotency key scoped to this writer. */
export type CorrectionRequest<R extends string | number> = Readonly<{
  version: 1;
  transactionId: string;
  baseRevision: number;
  operations: readonly Correction<R>[];
}>;
/** Host policy. Omit write to deny all corrections. Keep checks synchronous and side-effect free. */
export type CorrectionPolicy<R extends string | number> = Readonly<{
  actor: string;
  /** Return a monotonic integer that changes whenever permissions change. */
  version: () => number;
  /** Permit access to the source row or record identity. */
  row: (row: R) => boolean;
  /** Permit reads from the named field. */
  field: (name: string) => boolean;
  /** Additionally authorize this target for correction. */
  write?: (row: R, field: string) => boolean;
  /** Supply a monotonic clock in milliseconds. */
  now?: () => number;
  /** Observe redacted outcomes without receiving cell contents. */
  audit?: (
    event: Readonly<{ actor: string; transactionId: string; outcome: string }>,
  ) => void;
}>;
type Failure =
  | "expired"
  | "permission_denied"
  | "conflict"
  | "validation_failed"
  | "id_reused"
  | "budget_exceeded";
/** Only authorized reviews include values. Receipts carry the original accepted revision. */
export type CorrectionResult<R extends string | number> =
  | { ok: false; code: Failure }
  | {
      ok: true;
      code: "review";
      token: symbol;
      changes: readonly Correction<R>[];
      downstream: "unknown";
    }
  | { ok: true; code: "accepted" | "replayed"; revision: number };
type Target =
  { editor: WorkbookEditor; table: AgentTable } | { grid: RecordSession };
type Key<T extends Target> = T extends { grid: RecordSession }
  ? string
  : number;
class Denied extends Error {
  constructor(readonly code: Failure) {
    super(code);
  }
}
function fail(code: Failure = "validation_failed"): never {
  throw new Denied(code);
}
function valid(v: unknown) {
  return (
    v === null ||
    typeof v === "boolean" ||
    Number.isFinite(v) ||
    (typeof v === "string" && v.length <= 32768)
  );
}
function exact(v: object, keys: string[]) {
  return (
    v &&
    typeof v === "object" &&
    !Array.isArray(v) &&
    Object.keys(v).length === keys.length &&
    keys.every((k) => Object.hasOwn(v, k))
  );
}
function capture<R extends string | number>(input: CorrectionRequest<R>) {
  if (!exact(input, ["version", "transactionId", "baseRevision", "operations"]))
    fail();
  const { version, transactionId, baseRevision, operations } = input;
  if (
    version !== 1 ||
    typeof transactionId !== "string" ||
    !transactionId.trim() ||
    transactionId.length > 96 ||
    !Number.isSafeInteger(baseRevision) ||
    baseRevision < 0 ||
    !Array.isArray(operations) ||
    !operations.length ||
    operations.length > 100
  )
    fail();
  const seen = new Set<string>();
  const changes = Array.from(operations, (op) => {
    if (!exact(op, ["row", "field", "expected", "value"])) fail();
    const { row, field, expected, value } = op;
    if (
      !valid(value) ||
      !valid(expected) ||
      typeof field !== "string" ||
      !field ||
      field.length > 256 ||
      !(typeof row === "string"
        ? row.length > 0 && row.length <= 512
        : Number.isSafeInteger(row))
    )
      fail();
    const key = JSON.stringify([row, field]);
    if (seen.has(key)) fail();
    seen.add(key);
    return Object.freeze({ row, field, expected, value }) as Correction<R>;
  });
  const request = Object.freeze({
    version,
    transactionId,
    baseRevision,
    operations: Object.freeze(changes),
  });
  const intent = JSON.stringify(request);
  if (intent.length > 65536) fail("budget_exceeded");
  return { request, intent };
}
let nextWriter = 0;
/** Bind one local review queue to an editor and authenticated principal.
 * Tokens expire after one minute. Retain the writer for the full retry window.
 * At most 128 accepted or pending transaction IDs are kept, without eviction of receipts.
 */
export function createAgentWriter<T extends Target>(
  target: T,
  policy: CorrectionPolicy<Key<T>>,
) {
  type R = Key<T>;
  type Plan = ReturnType<typeof capture<R>> & {
    token: symbol;
    scope: number;
    expires: number;
    revision?: number;
  };
  const plans = new Map<string, Plan>();
  const prefix = "review-" + ++nextWriter + "-";
  const { actor, now: clock = () => performance.now() } = policy;
  function now() {
    const time = clock();
    if (!Number.isFinite(time)) {
      void Promise.resolve(time).catch(() => undefined);
      fail("expired");
    }
    return time;
  }
  const grid = "grid" in target ? target.grid : undefined;
  const editor = "editor" in target ? target.editor : undefined;
  const table =
    "editor" in target ? binding(target.editor, target.table) : undefined;
  if (!actor || typeof actor !== "string") throw Error("Missing principal");
  let busy = false;
  function remove(p: Plan) {
    plans.delete(p.request.transactionId);
  }
  function permission(fn: () => unknown) {
    try {
      const result = fn();
      if (result === true) return;
      if (result && typeof result === "object")
        void Promise.resolve(result).catch(() => undefined);
    } catch {
      /* Fail closed. */
    }
    fail("permission_denied");
  }
  function scope() {
    let v = 0;
    permission(() => {
      v = policy.version();
      if (!Number.isSafeInteger(v)) {
        void Promise.resolve(v).catch(() => undefined);
        return false;
      }
      return v >= 0;
    });
    return v;
  }
  function check(plan: Plan) {
    for (const { row, field } of plan.request.operations) {
      if (
        table &&
        (typeof row !== "number" ||
          row <= table.row ||
          row > table.row + table.rows ||
          !table.fields.includes(field))
      )
        fail("permission_denied");
      if (grid && typeof row !== "string") fail();
      permission(() => policy.row(row));
      permission(() => policy.field(field));
      permission(() => policy.write?.(row, field));
    }
    if (scope() !== plan.scope) fail("permission_denied");
    if (plan.revision !== undefined) return;
    if (now() >= plan.expires) fail("expired");
    if (
      (grid?.getState().revision ?? editor!.getChangeRevision()) !==
      plan.request.baseRevision
    )
      fail("conflict");
  }
  function prepare(plan: Plan) {
    const { operations, transactionId, baseRevision } = plan.request;
    if (editor && table) {
      const sheet = table.sheet();
      const writes = operations.map(({ row, field, expected, value }) => {
        const column = table.column + table.fields.indexOf(field);
        const cell = { row: row as number, column, sheetId: table.sheetId };
        if ((readStoredCell(sheet, cell) ?? null) !== expected)
          fail("conflict");
        return {
          ...cell,
          expected: expected ?? undefined,
          value: value ?? undefined,
          kind: "setCell" as const,
        };
      });
      const result = editor.preview({
        version: 1,
        transactionId: prefix + transactionId,
        baseRevision,
        operations: writes,
      });
      if (!result.ok || result.receipt) fail();
      return result.previewId;
    } else if (grid) {
      const state = grid.getState();
      for (const op of operations) {
        const column = state.columns.find((c) => c.field === op.field);
        const record = state.rows.find((r) => r.id === op.row);
        if (!column || !record || issue(column, op.value)) fail();
        if (record[op.field] !== op.expected) fail("conflict");
      }
    }
  }
  function execute(
    id: string,
    run: () => CorrectionResult<R>,
  ): CorrectionResult<R> {
    if (busy) return { ok: false, code: "conflict" };
    busy = true;
    let result: CorrectionResult<R>;
    try {
      for (const plan of plans.values())
        if (plan.revision === undefined && now() >= plan.expires) remove(plan);
      result = run();
    } catch (e) {
      result = {
        ok: false,
        code: e instanceof Denied ? e.code : "validation_failed",
      };
    }
    try {
      const pending = policy.audit?.({
        actor,
        transactionId: id,
        outcome: result.code,
      });
      void Promise.resolve(pending).catch(() => undefined);
    } catch {
      /* Audit failures cannot roll back an accepted write. */
    }
    busy = false;
    return result;
  }
  function review(p: Plan): CorrectionResult<R> {
    return p.revision === undefined
      ? {
          ok: true,
          code: "review",
          token: p.token,
          changes: p.request.operations,
          downstream: "unknown",
        }
      : { ok: true, code: "replayed", revision: p.revision };
  }
  function find(token: symbol) {
    return [...plans.values()].find((p) => p.token === token);
  }
  return {
    /** Authorize and validate all operations before showing an immutable proposal. */
    preview(input: CorrectionRequest<R>) {
      const id =
        typeof input?.transactionId === "string" &&
        input.transactionId.length <= 96
          ? input.transactionId
          : "";
      return execute(id, () => {
        const captured = capture(input);
        const previous = plans.get(captured.request.transactionId);
        if (previous) {
          if (previous.intent !== captured.intent) fail("id_reused");
          check(previous);
          return review(previous);
        }
        if (plans.size >= 128) fail("budget_exceeded");
        const plan: Plan = {
          ...captured,
          token: Symbol(),
          scope: scope(),
          expires: now() + 60000,
        };
        check(plan);
        // The editor has a smaller pending queue. Keep only the frozen request
        // while a human reviews it and prepare a fresh handle at approval.
        const handle = prepare(plan);
        if (handle) editor!.cancelPreview(handle);
        try {
          check(plan);
        } catch (e) {
          remove(plan);
          throw e;
        }
        plans.set(plan.request.transactionId, plan);
        return review(plan);
      });
    },
    /** Commit exactly the inspected operations, or return the original receipt on retry. */
    commit(token: symbol) {
      const p = find(token);
      return execute(p?.request.transactionId ?? "", () => {
        if (!p || find(token) !== p) fail("expired");
        check(p);
        if (p.revision !== undefined) return review(p);
        if (grid) {
          const result = grid.apply(
            p.request.baseRevision,
            p.request.operations.map(({ row, field, value }) => ({
              id: row as string,
              field,
              value,
            })),
          );
          if (!result.ok) fail();
          p.revision = result.revision;
        } else {
          const handle = prepare(p)!;
          // The last validator runs after host rules, immediately before publication.
          const release = editor!.registerValidator((_changes, current) => {
            if (current.revision !== p.request.baseRevision) return [];
            check(p);
            return [];
          });
          try {
            check(p);
            p.revision = editor!.commit(handle).revision;
          } finally {
            release();
            editor!.cancelPreview(handle);
          }
        }
        return { ok: true, code: "accepted", revision: p.revision };
      });
    },
    /** Discard a pending proposal without affecting accepted receipts. */
    cancel(token: symbol) {
      const p = find(token);
      if (!busy && p && p.revision === undefined) remove(p);
    },
  };
}
