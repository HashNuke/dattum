import { readStoredCell, type Worksheet } from "./workbook.js";
import type { WorkbookEditor } from "./transactions.js";

/** Explicit worksheet binding. Row and column locate the first header. Rows excludes the header. */
export type AgentTable = Readonly<{
  id: string;
  sheetId: string;
  row: number;
  column: number;
  rows: number;
  fields: readonly string[];
}>;
/** Trusted synchronous host policy. Increase version on every access change. */
export type AgentAccess = Readonly<{
  actor: string;
  /** Return a monotonic integer that changes whenever permissions change. */
  version: () => number;
  /** Permit reads from the named field. */
  field: (name: string) => boolean;
  /** Permit access to the source row or record identity. */
  row: (sourceRow: number) => boolean;
}>;
/** Resource limits for one scan. Timing and scheduling hooks support deterministic tests. */
export type ScanLimits = Readonly<{
  cells?: number;
  groups?: number;
  bytes?: number;
  milliseconds?: number;
  yieldEvery?: number;
  /** Supply a monotonic clock in milliseconds. */
  now?: () => number;
  /** Yield to the host before resuming the next chunk. */
  yieldTask?: () => Promise<void>;
}>;
/** A raw literal. Null represents an absent cell. */
export type AgentLiteral = string | number | boolean | null;
type Page = { version: 1; revision: number; limit: number; cursor?: symbol };
/** Select projected fields and optionally match one typed group key. */
export type ReadRange = Readonly<
  Page & {
    fields: readonly string[];
    where?: Readonly<{ field: string; equals: AgentLiteral }>;
  }
>;
/** One grouped sum, largest total first and first occurrence to break ties. */
export type GroupQuery = Readonly<Page & { groupBy: string; sum: string }>;
/** Redacted errors. No partial totals or cell contents are included. */
export type ReadFailure = {
  ok: false;
  code:
    | "invalid_binding"
    | "permission_denied"
    | "stale_cursor"
    | "revision_unavailable"
    | "budget_exceeded"
    | "cancelled"
    | "unsupported_query"
    | "derived_unavailable"
    | "cell_error";
};
/** A page of literal results at a single document revision and policy version. */
export type AgentPage<T> =
  | ReadFailure
  | {
      ok: true;
      revision: number;
      freshness: "literal";
      rows: T[];
      truncated: boolean;
      cursor?: symbol;
      skipped: number;
    };
type Detail = { row: number; values: AgentLiteral[] };
type Group = { key: AgentLiteral; total: number };
function fail(code: ReadFailure["code"]): never {
  throw new ReadError(code);
}
class ReadError extends Error {
  constructor(readonly code: ReadFailure["code"]) {
    super(code);
  }
}
function failure(e: unknown): ReadFailure {
  return {
    ok: false,
    code: e instanceof ReadError ? e.code : "permission_denied",
  };
}
function allowed(test: () => unknown) {
  try {
    const result = test();
    if (typeof result === "boolean") return result;
    if (result && typeof result === "object")
      void Promise.resolve(result).catch(() => undefined);
  } catch {
    /* Deny on policy failure. */
  }
  return fail("permission_denied");
}
function matchKeys(input: object, keys: string[]) {
  return (
    !!input &&
    typeof input === "object" &&
    !Array.isArray(input) &&
    Object.keys(input).every((k) => keys.includes(k))
  );
}
function numeric(x: number) {
  return Number.isSafeInteger(x) && x >= 0;
}
function text(x: string) {
  return typeof x === "string" && x.trim().length > 0 && x.length <= 256;
}
function literal(x: unknown) {
  return (
    x === null ||
    typeof x === "string" ||
    typeof x === "boolean" ||
    Number.isFinite(x)
  );
}
export function binding(editor: WorkbookEditor, source: AgentTable) {
  const { id, sheetId, row, column, rows } = source;
  const fields = Object.freeze(Array.from(source.fields));
  if (
    !text(id) ||
    !text(sheetId) ||
    !numeric(row) ||
    !numeric(column) ||
    !numeric(rows) ||
    row + rows >= 1048576 ||
    column + fields.length > 16384 ||
    !fields.length ||
    fields.length > 256 ||
    !fields.every(text) ||
    new Set(fields).size !== fields.length
  )
    throw RangeError("Invalid table");
  const generation = editor.getStructureRevision();
  function sheet() {
    if (generation !== editor.getStructureRevision()) fail("invalid_binding");
    const sheet = editor.getWorkbook().sheets.find((s) => s.id === sheetId);
    if (
      !sheet ||
      fields.some(
        (name, i) =>
          readStoredCell(sheet, { row, column: column + i }) !== name,
      )
    )
      fail("invalid_binding");
    return sheet;
  }
  return { id, sheetId, row, column, rows, fields, sheet };
}
function value(sheet: Worksheet, row: number, column: number) {
  const item = readStoredCell(sheet, { row, column });
  if (typeof item === "object")
    fail("formula" in item ? "derived_unavailable" : "cell_error");
  return item ?? null;
}
/** Bind a read-only client to one editor and principal. Pages rescan the immutable
 * snapshot. Local cursor handles expire after 60 seconds or 32 newer pages.
 */
export function createAgentReader(
  editor: WorkbookEditor,
  source: AgentTable,
  policy: AgentAccess,
  options: ScanLimits = {},
) {
  const table = binding(editor, source);
  const {
    cells = 500000,
    groups = 10000,
    bytes = 65536,
    milliseconds = 5000,
    yieldEvery = 4096,
    now = () => performance.now(),
    yieldTask = () => new Promise<void>((resolve) => setTimeout(resolve, 0)),
  } = options;
  if (
    !text(policy.actor) ||
    ![cells, groups, bytes, milliseconds, yieldEvery].every(
      (n) => numeric(n) && n > 0,
    )
  )
    throw RangeError("Invalid reader options");
  const cursors = new Map<
    symbol,
    { scope: number; key: string; offset: number; expires: number }
  >();
  function version() {
    const v = policy.version();
    if (!numeric(v)) {
      void Promise.resolve(v).catch(() => undefined);
      fail("permission_denied");
    }
    return v;
  }
  function field(name: string) {
    if (!table.fields.includes(name) || !allowed(() => policy.field(name)))
      fail("permission_denied");
    return table.column + table.fields.indexOf(name);
  }
  function output(result: unknown) {
    // Bound allocation even when many worksheet cells share a long string.
    let remaining = bytes;
    function charge(item: unknown) {
      remaining -= typeof item === "string" ? item.length + 2 : 1;
      if (remaining < 0) fail("budget_exceeded");
      if (item && typeof item === "object")
        for (const child of Object.values(item)) charge(child);
    }
    charge(result);
    if (new TextEncoder().encode(JSON.stringify(result)).length > bytes)
      fail("budget_exceeded");
  }
  async function scan(
    request: ReadRange | GroupQuery,
    group: boolean,
    signal?: AbortSignal,
  ): Promise<AgentPage<Detail | Group>> {
    try {
      const start = now(),
        scope = version();
      const common = ["version", "revision", "limit", "cursor"];
      if (
        !matchKeys(request, [
          ...common,
          ...(group ? ["groupBy", "sum"] : ["fields", "where"]),
        ]) ||
        request.version !== 1
      )
        fail("unsupported_query");
      const { revision, limit, cursor } = request;
      if (!numeric(revision) || !numeric(limit) || limit < 1 || limit > 100)
        fail("unsupported_query");
      const query = request as GroupQuery,
        read = request as ReadRange;
      const where = group ? undefined : read.where;
      if (
        where !== undefined &&
        (!matchKeys(where, ["field", "equals"]) ||
          !text(where.field) ||
          !literal(where.equals))
      )
        fail("unsupported_query");
      const filter = where && { field: where.field, equals: where.equals };
      const input = group ? [query.groupBy, query.sum] : read.fields;
      if (!Array.isArray(input) || !input.length || input.length > 256)
        fail("unsupported_query");
      const fields = Array.from(input);
      if (typeof filter?.equals === "string" && filter.equals.length > bytes)
        fail("budget_exceeded");
      if (
        !fields.every(text) ||
        (!group && new Set(fields).size !== fields.length)
      )
        fail("unsupported_query");
      const signature = JSON.stringify([
        revision,
        limit,
        group,
        fields,
        filter,
      ]);
      let offset = 0;
      if (cursor !== undefined) {
        const page = cursors.get(cursor);
        if (
          !page ||
          page.scope !== scope ||
          page.expires <= start ||
          page.key !== signature ||
          editor.getChangeRevision() !== revision
        )
          fail("stale_cursor");
        offset = page.offset;
      }
      function check() {
        if (signal?.aborted) fail("cancelled");
        if (version() !== scope) fail("permission_denied");
        if (editor.getChangeRevision() !== revision)
          fail("revision_unavailable");
        if (now() - start >= milliseconds) fail("budget_exceeded");
      }
      check();
      const columns = fields.map(field),
        match = filter && field(filter.field);
      const sheet = table.sheet();
      const totals = new Map<AgentLiteral, Group>(),
        details: Detail[] = [];
      let skipped = 0,
        work = 0,
        matched = 0;
      for (let i = 1; i <= table.rows; i++) {
        if (i > 1 && (i - 1) % yieldEvery === 0) {
          await yieldTask();
          check();
        }
        if ((work += columns.length + (filter ? 1 : 0)) > cells)
          fail("budget_exceeded");
        const row = table.row + i;
        if (!allowed(() => policy.row(row))) continue;
        if (filter && value(sheet, row, match!) !== filter.equals) continue;
        if (group) {
          const key = value(sheet, row, columns[0]),
            amount = value(sheet, row, columns[1]);
          if (typeof amount !== "number") {
            skipped++;
            continue;
          }
          const entry = totals.get(key) ?? { key, total: 0 };
          entry.total += amount;
          if (!Number.isFinite(entry.total)) fail("cell_error");
          totals.set(key, entry);
          if (totals.size > groups) fail("budget_exceeded");
        } else if (matched++ >= offset) {
          if (details.length === limit) break;
          details.push({
            row,
            values: columns.map((column) => value(sheet, row, column)),
          });
        }
      }
      const list = group
        ? [...totals.values()].sort((a, b) => b.total - a.total).slice(offset)
        : details;
      const truncated = group ? list.length > limit : matched > offset + limit;
      const next = truncated ? Symbol("page") : undefined;
      const result = {
        ok: true as const,
        revision,
        freshness: "literal" as const,
        skipped,
        rows: list.slice(0, limit),
        truncated,
        cursor: next,
      };
      output(result);
      check();
      if (next) {
        if (cursors.size >= 32) cursors.delete(cursors.keys().next().value!);
        cursors.set(next, {
          scope,
          key: signature,
          offset: offset + limit,
          expires: now() + 60000,
        });
      }
      return result;
    } catch (e) {
      return failure(e);
    }
  }
  return {
    /** Discover visible headers without reporting physical row counts. */
    describe() {
      try {
        const scope = version(),
          revision = editor.getChangeRevision();
        table.sheet();
        const result = {
          ok: true as const,
          revision,
          tableId: table.id,
          fields: table.fields.filter((name) =>
            allowed(() => policy.field(name)),
          ),
        };
        if (version() !== scope || revision !== editor.getChangeRevision())
          fail("permission_denied");
        output(result);
        return result;
      } catch (e) {
        return failure(e);
      }
    },
    /** Read authorized rows in physical order. */
    readRange: (request: ReadRange, signal?: AbortSignal) =>
      scan(request, false, signal) as Promise<AgentPage<Detail>>,
    /** Compute a bounded aggregate over all authorized rows before paging. */
    query: (request: GroupQuery, signal?: AbortSignal) =>
      scan(request, true, signal) as Promise<AgentPage<Group>>,
  };
}
