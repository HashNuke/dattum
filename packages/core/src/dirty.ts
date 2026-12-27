import type {
  ChangeSource,
  ChangeSet,
  ChangeTarget,
  ValueChange,
} from "./changes.js";

/** Stable record ID or worksheet row, with the sheet omitted for a standalone grid. */
export type DirtyRow = Readonly<
  { id: string } | { sheetId?: string; row: number }
>;
/** Opaque by identity. Only the latest outstanding checkpoint can be acknowledged. */
export type SaveCheckpoint = Readonly<{ revision: number }>;

function rowKey(t: DirtyRow) {
  return JSON.stringify("id" in t ? [t.id] : [t.sheetId, t.row]);
}
function cellKey(t: ChangeTarget) {
  return JSON.stringify(
    "id" in t ? [t.id, t.field] : [t.sheetId, t.row, t.column],
  );
}
function count<K>(map: Map<K, number>, key: K, delta: number) {
  const n = (map.get(key) ?? 0) + delta;
  if (n) map.set(key, n);
  else map.delete(key);
}
function target(c: ValueChange): ChangeTarget {
  if ("id" in c) return Object.freeze({ id: c.id, field: c.field });
  const { row, column, sheetId } = c;
  return Object.freeze(
    sheetId === undefined ? { row, column } : { row, column, sheetId },
  );
}
// Formula caches are derived data. Only the stored source participates in dirty comparison.
function equal(a: ValueChange["value"], b: ValueChange["value"]) {
  if (a === b) return true;
  if (
    a &&
    b &&
    typeof a === "object" &&
    typeof b === "object" &&
    "error" in a &&
    "error" in b
  )
    return a.error === b.error;
  return (
    !!a &&
    !!b &&
    typeof a === "object" &&
    typeof b === "object" &&
    "formula" in a &&
    "formula" in b &&
    a.formula === b.formula
  );
}
type WorksheetTarget = Extract<ChangeTarget, { row: number }>;
function checkLimit(limit: number) {
  if (!Number.isInteger(limit) || limit < 0 || limit > 10000)
    throw RangeError("Invalid change limit");
}
function index() {
  const cells = new Map<
    string,
    { target: ChangeTarget; original: ValueChange["previous"] }
  >();
  // Share each identity with the global map. Per-sheet reads stop at
  // the requested limit even if an earlier sheet contains 100,000 edits.
  const sheets = new Map<string | undefined, Set<WorksheetTarget>>();
  const rows = new Map<string, number>();
  // Only an empty append and its inverse are possible. Toggling a
  // stable ID twice returns to the saved roster, even during a save.
  const roster = new Map<string, "add" | "remove">();
  // Hiding preserves every stored cell. Compare visibility against its
  // own save baseline, independently of creation/removal for the same ID.
  const visibility = new Map<string, "hidden" | "visible">();
  let hidden = 0;
  function visible(target: DirtyRow) {
    return (
      "id" in target ||
      target.sheetId === undefined ||
      roster.get(target.sheetId) !== "remove"
    );
  }
  let tables: string | undefined;
  let conditions: string | undefined;
  let layout: string | undefined;
  let formatting: string | undefined;
  let schema: string | undefined;
  function apply(batch: ChangeSet) {
    for (const change of batch.changes) {
      const key = cellKey(change);
      const entry = cells.get(key);
      let identity: ChangeTarget;
      if (entry) {
        if (!equal(entry.original, change.value)) continue;
        identity = entry.target;
        cells.delete(key);
      } else {
        if (equal(change.previous, change.value)) continue;
        identity = target(change);
        cells.set(key, { target: identity, original: change.previous });
      }
      const delta = entry ? -1 : 1;
      count(rows, rowKey(change), delta);
      if (!("id" in identity)) {
        const { sheetId } = identity;
        let targets = sheets.get(sheetId);
        if (entry) {
          targets!.delete(identity);
          if (!targets!.size) sheets.delete(sheetId);
        } else {
          if (!targets) sheets.set(sheetId, (targets = new Set()));
          targets.add(identity);
        }
      }
    }
    if (batch.sheet?.action === "visibility") {
      const { id, previous, value } = batch.sheet;
      const saved = visibility.get(id) ?? previous;
      if (value === saved) visibility.delete(id);
      else visibility.set(id, saved);
    } else if (batch.sheet) {
      const { id, action } = batch.sheet;
      // A save may include cells on a sheet that undo has just removed.
      // Preserve their baseline for redo but omit unreachable coordinates.
      const count = sheets.get(id)?.size ?? 0;
      hidden += action === "remove" ? count : -count;
      if (roster.has(id)) roster.delete(id);
      else roster.set(id, action);
    }
    if (batch.tables) {
      tables ??= JSON.stringify(batch.tables.previous);
      if (tables === JSON.stringify(batch.tables.value)) tables = undefined;
    }
    if (batch.conditions) {
      conditions ??= JSON.stringify(batch.conditions.previous);
      if (conditions === JSON.stringify(batch.conditions.value))
        conditions = undefined;
    }
    if (batch.layout) {
      layout ??= JSON.stringify(batch.layout.previous);
      if (layout === JSON.stringify(batch.layout.value)) layout = undefined;
    }
    if (batch.formatting) {
      formatting ??= JSON.stringify(batch.formatting.previous);
      if (formatting === JSON.stringify(batch.formatting.value))
        formatting = undefined;
    }
    if (batch.schema) {
      schema ??= JSON.stringify(batch.schema.previous);
      if (schema === JSON.stringify(batch.schema.value)) schema = undefined;
    }
  }
  return {
    cells,
    rows,
    visible,
    get changedVisibility() {
      return visibility.size > 0;
    },
    get changedSheets() {
      return roster.size > 0;
    },
    get count() {
      return cells.size - hidden;
    },
    sheet(id?: string) {
      if (id === undefined || roster.get(id) !== "remove")
        return sheets.get(id);
    },
    apply,
    get tables() {
      return tables !== undefined;
    },
    get conditions() {
      return conditions !== undefined;
    },
    get layout() {
      return layout !== undefined;
    },
    get formatting() {
      return formatting !== undefined;
    },
    get schema() {
      return schema !== undefined;
    },
  };
}

/**
 * Establish a clean baseline at registration. Track only touched identities.
 * The snapshot separates added or removed sheets (`sheets`) from net
 * changes to existing tabs (`visibility`). Neither creates cell markers.
 * Undoing to the original value removes a marker. Saving starts a second
 * incremental index so later edits survive an acknowledgement, even if they
 * revert to the old baseline. Dispose before replacing the editor.
 * @example
 * ```ts
 * const tracker = createDirtyTracker(editor);
 * const captured = editor.getWorkbook();
 * const token = tracker.checkpoint();
 * try {
 *   await save(captured);
 *   tracker.acknowledge(token);
 * } catch {
 *   tracker.fail(token);
 * }
 * tracker.dispose();
 * ```
 */
export function createDirtyTracker(editor: ChangeSource) {
  let revision = editor.getChangeRevision();
  let current = index();
  let pending:
    { token: SaveCheckpoint; changes: ReturnType<typeof index> } | undefined;
  let source: ChangeSource | undefined = editor;
  const listeners = new Set<() => void>();
  function snapshot() {
    const count = current.count,
      schema = current.schema;
    return Object.freeze({
      revision,
      count,
      schema,
      sheets: current.changedSheets,
      visibility: current.changedVisibility,
      tables: current.tables,
      conditions: current.conditions,
      layout: current.layout,
      formatting: current.formatting,
      dirty:
        !!count ||
        current.changedSheets ||
        current.changedVisibility ||
        schema ||
        current.formatting ||
        current.layout ||
        current.conditions ||
        current.tables,
      saving: !!pending,
    });
  }
  let state = snapshot();
  function refresh() {
    state = snapshot();
    for (const listener of [...listeners]) {
      if (!listeners.has(listener)) continue;
      try {
        listener();
      } catch {
        console.error("Dirty subscriber failed");
      }
    }
  }
  let stop: (() => void) | undefined = editor.subscribeChanges((batch) => {
    if (!source) return;
    revision = batch.revision;
    current.apply(batch);
    pending?.changes.apply(batch);
    refresh();
  });
  function active() {
    if (!source) throw Error("Tracker disposed");
    return source;
  }
  return {
    /** Stable snapshot for external-store subscriptions, including data revision and saving state. */
    getSnapshot: () => state,
    /** Observe revisions and checkpoint changes. Returns cleanup. */
    subscribe(listener: () => void) {
      active();
      const notify = () => listener();
      listeners.add(notify);
      return () => {
        listeners.delete(notify);
      };
    },
    /** Whether a worksheet has dirty cells. Omit the ID for a standalone sheet. */
    hasSheet: (sheetId?: string) => !!current.sheet(sheetId),
    /** Count net changed cells on just one worksheet in constant time.
     * Omit the ID for a standalone sheet. Record fields are excluded. */
    sheetCount: (sheetId?: string) => current.sheet(sheetId)?.size ?? 0,
    /** List changed coordinates for a single worksheet in first-change order.
     * Omit the ID for a standalone sheet. Defaults to 100 results.
     * @throws RangeError for a non-integer limit or a limit outside 0 to 10,000.
     * @example const changes = tracker.listSheet("sales", 25);
     */
    listSheet(sheetId?: string, limit = 100) {
      checkLimit(limit);
      const result: WorksheetTarget[] = [];
      for (const identity of current.sheet(sheetId) ?? []) {
        if (result.length === limit) break;
        result.push(identity);
      }
      return Object.freeze(result);
    },
    /** Test a stable record or source row without scanning changed cells. */
    hasRow: (row: DirtyRow) =>
      current.visible(row) && current.rows.has(rowKey(row)),
    /** Test a cell or field without exposing its contents. */
    hasCell: (cell: ChangeTarget) =>
      current.visible(cell) && current.cells.has(cellKey(cell)),
    /** List up to 100 changed identities by default. The maximum is 10,000. */
    list(limit = 100) {
      checkLimit(limit);
      const result: ChangeTarget[] = [];
      for (const entry of current.cells.values()) {
        if (result.length === limit) break;
        if (current.visible(entry.target)) result.push(entry.target);
      }
      return Object.freeze(result);
    },
    /** Capture the document first, then call this synchronously to start or supersede a save. */
    checkpoint() {
      if (revision !== active().getChangeRevision())
        throw Error("Wait for pending change notifications");
      const token = Object.freeze({ revision });
      pending = { token, changes: index() };
      refresh();
      return token;
    },
    /** Accept this checkpoint only if still outstanding. Later edits remain dirty. */
    acknowledge(token: SaveCheckpoint) {
      if (!pending || pending.token !== token) return false;
      current = pending.changes;
      pending = undefined;
      refresh();
      return true;
    },
    /** Release the outstanding checkpoint after failure without changing the baseline. */
    fail(token: SaveCheckpoint) {
      if (!pending || pending.token !== token) return false;
      pending = undefined;
      refresh();
      return true;
    },
    /** Detach observers and release tracked values. Already delivered snapshots remain valid. */
    dispose() {
      // The editor may prohibit unsubscribing during a protected read.
      // Keep the connection intact so the caller can retry afterward.
      if (!stop) return;
      stop();
      stop = source = undefined;
      pending = undefined;
      listeners.clear();
      current = index();
      state = snapshot();
    },
  };
}
/** An optional incremental view of changes since the last acknowledged save. */
export type DirtyTracker = ReturnType<typeof createDirtyTracker>;
