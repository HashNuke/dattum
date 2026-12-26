import {
  append,
  define,
  emptyTables,
  tableAt,
  type Tables,
  type TableDefinition,
} from "./tables.js";
import { intersects } from "./layout.js";
import {
  checkConditions,
  emptyConditions,
  type Conditions,
} from "./conditions.js";
import {
  emptyLayout,
  patchLayout,
  mergeAt,
  type Layout,
  type LayoutEdit,
} from "./layout.js";
import { emptyFormats, patchFormats, type Formats } from "./styles.js";
import { referenceActions, type ReferenceActions } from "./structural.js";
import { parseFormula } from "./expression.js";
import { writable } from "./formatters.js";
import { changeFeed, type ChangeSource } from "./changes.js";
import { commands } from "./commands.js";
import type { Editor } from "./index.js";
import {
  localTransactions,
  Rejection,
  type Transactions,
  type Diagnostic,
} from "./proposals.js";
import {
  blockIndex,
  ownWorkbook,
  sealWorkbook,
  readStoredCell,
  type StoredValue,
  type Workbook,
  type Worksheet,
} from "./workbook.js";
import type { Cell } from "./index.js";

/** One typed replacement. Pass undefined explicitly to clear a populated cell. */
export type CellWrite = Cell &
  Readonly<{ sheetId: string; value: string | boolean | number | undefined }>;

/** Explicit formula intent. Omit the equals sign. Pass undefined to clear a formula. */
export type FormulaWrite = Cell &
  Readonly<{ sheetId: string; formula: string | undefined }>;
type Replacement = Cell &
  Readonly<{ sheetId: string; value: StoredValue | undefined }>;
/** A validated replacement and the previous value used for undo. */
export type CellChange = Replacement &
  Readonly<{ previous: StoredValue | undefined }>;

/** A synchronous rule on actual changes. Return an empty array to accept, or diagnostics indexed by change. */
export type WorkbookValidator = (
  changes: readonly CellChange[],
  current: Workbook,
  nextFormats?: Formats,
  nextLayout?: Layout,
  nextConditions?: Conditions,
  nextTables?: Tables,
) => readonly Diagnostic[];

/** A local workbook session. Selection and draft text belong to the presenter. */
export interface WorkbookEditor
  extends
    Transactions,
    ReferenceActions,
    ChangeSource,
    Pick<Editor, "registerCommand" | "dispatchCommand"> {
  /** Register a local rule for all changes, including preview and history. Call the returned cleanup to remove it. */
  registerValidator(validate: WorkbookValidator): () => void;
  /** Return the current immutable revision. */
  getWorkbook(): Workbook;
  /** Monotonic generation for invalidating coordinate-bound integrations after insertion, undo or redo. */
  getStructureRevision(): number;
  /** Commit a batch atomically. Returns the resulting revision, unchanged for a no-op.
   * @throws Error on stale revision, duplicate targets, invalid coordinates or type errors.
   */
  apply(baseRevision: number, writes: readonly CellWrite[]): number;
  /** Define a named worksheet source and fill its optional product column. */
  defineTable(baseRevision: number, definition: TableDefinition): number;
  /** Append one row of literals, omitting the derived product. Throws on occupied targets. */
  appendTable(
    baseRevision: number,
    name: string,
    values: readonly (string | boolean | number)[],
  ): number;
  /** Replace the complete ordered set of conditional rules. Pass an empty array to clear. */
  setConditions(baseRevision: number, rules: Conditions): number;
  /** Validate and commit merges, unmerges and persistent column widths atomically. */
  applyLayout(baseRevision: number, edits: readonly LayoutEdit[]): number;
  /** Apply numeric codes or complete appearance ranges atomically. Stale revisions and unsupported codes throw. */
  applyFormats(baseRevision: number, ranges: Formats): number;
  /** Commit supported formula sources atomically with the same validators and history as scalar edits. */
  applyFormulas(baseRevision: number, writes: readonly FormulaWrite[]): number;
  /** Restore the previous document as a new revision. False when history is empty. */
  undo(): boolean;
  /** Whether an undo is available. */
  canUndo(): boolean;
  /** Restore an undone batch as a new revision. A new edit discards redo. */
  redo(): boolean;
  /** Whether there is a batch available to redo. */
  canRedo(): boolean;
  /** Retained batches and their combined cell count. Oldest entries expire beyond 100 batches or 100,000 cells. Count policy coordinates separately. One structural batch may retain 500,000 changes and as many policy coordinates. */
  history(): Readonly<{ undo: number; redo: number; cells: number }>;
  /** Listen for successful changes. Call the returned function to unsubscribe. */
  subscribe(listener: () => void): () => void;
}

/**
 * Interpret a draft according to the original type. New values default to literal text.
 * @throws Error for invalid decimal/Boolean input or read-only formula and error cells.
 */
export function parseCellEdit(
  previous: StoredValue | undefined,
  text: string,
): CellWrite["value"] {
  if (typeof previous === "object")
    throw Error("Formula and error cells are read-only");
  if (!text) return undefined;
  if (typeof previous === "number") {
    if (
      !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text) ||
      !Number.isFinite(Number(text))
    )
      throw Error("Enter a finite decimal number");
    return Number(text) || 0;
  }
  if (typeof previous === "boolean") {
    if (!/^(true|false)$/i.test(text)) throw Error("Enter TRUE or FALSE");
    return text.toLowerCase() === "true";
  }
  return text;
}

type Line = Record<number, StoredValue>;
type Group = Record<number, Line>;
function replace(sheet: Worksheet, writes: Replacement[]): Worksheet {
  const blocks: Record<number, Group> = { ...sheet.blocks };
  let { rows, columns } = sheet;
  let shrink = false;
  // Clone each touched block and row only once. Unchanged frozen records remain shared.
  for (const { row, column, value } of writes) {
    const key = blockIndex(row);
    if (!blocks[key] || Object.isFrozen(blocks[key]))
      blocks[key] = { ...blocks[key] };
    const group = blocks[key];
    if (!group[row] || Object.isFrozen(group[row]))
      group[row] = { ...group[row] };
    if (value === undefined) {
      delete group[row][column];

      shrink ||= columns === column + 1 || rows === row + 1;
    } else {
      group[row][column] = value;
      rows = Math.max(rows, row + 1);
      columns = Math.max(columns, column + 1);
    }
  }
  if (shrink) {
    rows = 0;
    columns = 0;
  }
  for (const index in blocks) {
    const group = blocks[index];
    if (!shrink && Object.isFrozen(group)) continue;
    for (const key in group) {
      const line = group[key];
      // Clean a cleared row once, even when undoing thousands of adjacent writes.
      if (!Object.isFrozen(line) && !Object.keys(line).length) {
        delete group[key];
        continue;
      }
      if (shrink) {
        rows = Math.max(rows, Number(key) + 1);
        columns = Math.max(columns, Number(Object.keys(line).at(-1)) + 1);
      }
      Object.freeze(line);
    }
    if (!Object.isFrozen(group) && !Object.keys(group).length)
      delete blocks[index];
    Object.freeze(group);
  }
  return Object.freeze({
    ...sheet,
    rows,
    columns,
    blocks: Object.freeze(blocks),
  });
}

// This internal writer is only captured by the authored-workbook constructor.
// No editor, agent request, import or collaboration host receives it.
export type EntryActions = Transactions &
  Pick<WorkbookEditor, "apply"> & {
    replace(base: number, write: Replacement): number;
  };
type WriteMode = "scalar" | "entry" | "formula" | "formula-entry" | "history";
export function workbookEditor(
  initial: Workbook,
  attach?: (entry: EntryActions) => void,
): WorkbookEditor {
  let current = ownWorkbook(initial);
  const feed = changeFeed();
  type Batch = readonly CellChange[];
  // Tie sparse before/after metadata to the same history entry as its cell changes.
  const formatting = new WeakMap<
    Batch,
    Readonly<{ previous: Formats; value: Formats }>
  >();
  function remember(changes: Batch, value: Formats) {
    const previous = current.formats ?? emptyFormats;
    if (JSON.stringify(previous) !== JSON.stringify(value))
      formatting.set(changes, Object.freeze({ previous, value }));
  }
  const layouts = new WeakMap<
    Batch,
    Readonly<{ previous: Layout; value: Layout }>
  >();
  const conditions = new WeakMap<
    Batch,
    Readonly<{ previous: Conditions; value: Conditions }>
  >();
  const tableHistory = new WeakMap<
    Batch,
    Readonly<{ previous: Tables; value: Tables }>
  >();
  let structureRevision = 0;
  const protections = new WeakMap<
    Batch,
    { insertion: boolean; coordinates: number; check: () => void }
  >();
  function recheck(batch: Batch) {
    const hooks = protections.get(batch);
    if (!hooks) return;
    preparing = true;
    try {
      hooks.check();
    } finally {
      preparing = false;
    }
  }
  const past: Batch[] = [],
    future: Batch[] = [];
  const listeners = new Set<() => void>();
  function retained() {
    return [...past, ...future].reduce(
      (n, batch) =>
        n + batch.length + (protections.get(batch)?.coordinates ?? 0),
      0,
    );
  }
  const rules = new Set<WorkbookValidator>();
  let preparing = false;
  const getChangeRevision = () => current.revision;
  function guard() {
    writable({ getChangeRevision, subscribeChanges: feed.subscribeChanges });
    if (preparing) throw Error("Cannot change the editor during validation");
  }
  function prepare(
    baseRevision: number,
    writes: readonly Replacement[],
    mode: WriteMode = "scalar",
    formats?: Formats,
    layout?: Layout,
    next?: Conditions,
    tables?: Tables,
  ): Batch {
    guard();
    preparing = true;
    try {
      return validate(
        baseRevision,
        writes,
        mode,
        formats,
        layout,
        next,
        tables,
      );
    } finally {
      preparing = false;
    }
  }
  function validate(
    baseRevision: number,
    writes: readonly Replacement[],
    mode: WriteMode = "scalar",
    formats?: Formats,
    layout?: Layout,
    next?: Conditions,
    tables?: Tables,
  ): Batch {
    const indices: number[] = [];
    if (baseRevision !== current.revision)
      throw new Rejection({
        code: "stale",
        field: "baseRevision",
        message: "Stale workbook revision",
      });
    const maxWrites = mode === "history" ? 500000 : 100000;
    if (writes.length > maxWrites)
      throw RangeError("At most " + maxWrites + " writes");
    const changes: CellChange[] = [];
    const seen = new Set<string>();
    for (const write of writes) {
      if (seen.size === maxWrites)
        throw RangeError("At most " + maxWrites + " writes");
      const operationIndex = seen.size;
      function reject(code: string, field: string, message: string): never {
        throw new Rejection({ code, field, message, operationIndex });
      }
      const { sheetId, row, column, value } = write;
      const sheet = current.sheets.find((s) => s.id === sheetId);
      if (!sheet) return reject("bounds", "sheetId", "Unknown sheet");
      let previous;
      try {
        previous = readStoredCell(sheet, { row, column });
      } catch {
        return reject("bounds", "position", "Invalid worksheet position");
      }
      let typeLocked = mode === "scalar";
      if (!tables) {
        const owner = tableAt(current, sheetId, { row, column });
        if (owner) {
          typeLocked = true;
          if (
            row === owner.row ||
            (owner.product && column === owner.column + owner.columns - 1)
          )
            return reject(
              "table",
              "position",
              "Protected table header or calculated field",
            );
          if (
            owner.product &&
            [owner.product.left, owner.product.right].includes(
              owner.fields[column - owner.column],
            ) &&
            typeof value !== "number"
          )
            return reject(
              "table",
              "value",
              "Expected a numeric product operand",
            );
        }
      }
      const merged = mergeAt(layout ? { ...current, layout } : current, {
        sheetId,
        row,
        column,
      });
      if (
        merged &&
        (row !== merged.row || column !== merged.column) &&
        (mode !== "history" || value !== undefined)
      )
        return reject(
          "merged",
          "position",
          "Cannot write to a covered merged cell",
        );
      const id = JSON.stringify([sheetId, row, column]);
      if (seen.has(id))
        return reject("duplicate", "position", "Duplicate write");
      seen.add(id);
      if (mode === "formula" || mode === "formula-entry") {
        // Only the authored entry writer supplies a checked formula or parsed
        // scalar here. Table fields and imported caches remain protected.
        if (mode === "formula-entry") {
          if (typeLocked)
            return reject("table", "value", "Protected table field");
          if (
            typeof previous === "object" &&
            "cached" in previous &&
            previous.cached !== undefined
          )
            return reject("readOnly", "value", "Read-only cell");
        }
        if (typeof previous === "object" && !("formula" in previous))
          return reject("readOnly", "value", "Read-only cell");
        if (
          value === undefined &&
          previous !== undefined &&
          typeof previous !== "object"
        )
          return reject("type", "value", "Expected a formula");
        if (
          typeof previous === "object" &&
          "formula" in previous &&
          typeof value === "object" &&
          "formula" in value &&
          value.formula === previous.formula
        )
          continue;
      }
      if (mode === "scalar" || mode === "entry") {
        if (typeof previous === "object")
          return reject("readOnly", "value", "Read-only cell");
        if ("expected" in write && write.expected !== previous)
          return reject("expected", "expected", "Unexpected existing value");
        if (
          !Object.hasOwn(write, "value") ||
          (value !== undefined &&
            (!["string", "number", "boolean"].includes(typeof value) ||
              (typeof value === "number" && !Number.isFinite(value)) ||
              (typeLocked &&
                previous !== undefined &&
                typeof previous !== typeof value)))
        )
          return reject("type", "value", "Invalid cell type");
      }
      if (value === previous) continue;

      indices.push(operationIndex);
      changes.push(
        Object.freeze({
          sheetId,
          row,
          column,
          previous,
          value: value === 0 ? 0 : value,
        }),
      );
    }
    if (formats) remember(changes, formats);
    if (layout) {
      const previous = current.layout ?? emptyLayout;
      if (JSON.stringify(previous) !== JSON.stringify(layout))
        layouts.set(changes, Object.freeze({ previous, value: layout }));
    }
    if (next) {
      const previous = current.conditions ?? emptyConditions;
      if (JSON.stringify(previous) !== JSON.stringify(next))
        conditions.set(changes, Object.freeze({ previous, value: next }));
    }
    if (
      layout?.some(
        (m) =>
          m.kind === "merge" &&
          current.tables?.some(
            (t) => m.sheetId === t.sheetId && intersects(m, t),
          ),
      )
    )
      throw Error("Merge overlaps a table");
    if (tables)
      tableHistory.set(
        changes,
        Object.freeze({
          previous: current.tables ?? emptyTables,
          value: tables,
        }),
      );
    const changed =
      changes.length ||
      formatting.has(changes) ||
      layouts.has(changes) ||
      conditions.has(changes) ||
      tableHistory.has(changes);
    if (changed && current.revision === Number.MAX_SAFE_INTEGER)
      throw new RangeError("Revision exhausted");
    Object.freeze(changes);
    if (changed)
      for (const rule of rules) {
        const diagnostics = rule(
          changes,
          current,
          formats,
          layout,
          next,
          tables,
        );
        if (!Array.isArray(diagnostics))
          throw Error("Expected synchronous validation diagnostics");
        if (diagnostics.length) {
          const issue: Diagnostic = diagnostics[0];
          throw new Rejection({
            ...issue,
            operationIndex:
              issue.operationIndex === undefined
                ? undefined
                : indices[issue.operationIndex],
          });
        }
      }
    return changes;
  }
  function changeTable(
    revision: number,
    plan: () => { tables: Tables; writes: readonly Replacement[] },
  ) {
    guard();
    if (revision !== current.revision) throw Error("Stale workbook revision");
    preparing = true;
    let batch: Batch;
    try {
      const { tables, writes } = plan();
      batch = validate(
        revision,
        writes,
        "history",
        undefined,
        undefined,
        undefined,
        tables,
      );
    } finally {
      preparing = false;
    }
    return publish(batch, "apply");
  }
  function publish(
    changes: Batch,
    kind: "apply" | "entry" | "formula-entry" | "undo" | "redo",
    accept?: (revision: number) => void,
    transactionId?: string,
  ) {
    const style = formatting.get(changes);
    const layout = layouts.get(changes);
    const conditional = conditions.get(changes);
    const table = tableHistory.get(changes);
    if (!changes.length && !style && !layout && !conditional && !table) {
      accept?.(current.revision);
      return current.revision;
    }
    const grouped = new Map<string, Replacement[]>();
    for (const change of changes) {
      if (!grouped.has(change.sheetId)) grouped.set(change.sheetId, []);
      grouped.get(change.sheetId)!.push(change);
    }
    const sheets = current.sheets.map((sheet) => {
      const batch = grouped.get(sheet.id);
      return batch ? replace(sheet, batch) : sheet;
    });
    const revision = current.revision + 1;
    current = sealWorkbook({
      ...current,
      ...(style ? { formats: style.value } : {}),
      ...(layout ? { layout: layout.value } : {}),
      ...(conditional ? { conditions: conditional.value } : {}),
      ...(table ? { tables: table.value } : {}),
      revision,
      sheets: Object.freeze(sheets),
    });
    if (table || protections.get(changes)?.insertion) structureRevision++;
    if (kind !== "undo" && kind !== "redo") {
      future.length = 0;
      past.push(changes);
      while (past.length > 100 || (past.length > 1 && retained() > 100000))
        past.shift();
    } else if (kind === "undo") future.push(past.pop()!);
    else past.push(future.pop()!);
    accept?.(revision);
    feed.emit({
      revision,
      transactionId,
      origin: kind,
      changes,
      ...(style ? { formatting: style } : {}),
      ...(layout ? { layout } : {}),
      ...(conditional ? { conditions: conditional } : {}),
      ...(table ? { tables: table } : {}),
    });
    // A listener cannot roll back an accepted write or starve later subscribers.
    for (const notify of [...listeners]) {
      try {
        notify();
      } catch (error) {
        console.error("Workbook subscription failed", error);
      }
    }
    return revision;
  }
  // Keep the entry parser's plans separate from version-one transactions.
  // The same limits, validation and commit-time checks apply to both.
  if (attach) {
    const entry = localTransactions(
      (base, writes) => prepare(base, writes, "entry"),
      (batch, accept, id) => publish(batch, "entry", accept, id),
    );
    attach({
      replace: (base, write) =>
        publish(prepare(base, [write], "formula-entry"), "formula-entry"),
      apply: (base, writes) => publish(prepare(base, writes, "entry"), "entry"),
      preview(request) {
        guard();
        return entry.preview(request);
      },
      commit(id) {
        guard();
        return entry.commit(id);
      },
      cancelPreview(id) {
        guard();
        entry.cancelPreview(id);
      },
    });
  }
  const transactions = localTransactions(prepare, (batch, accept, id) =>
    publish(batch, "apply", accept, id),
  );
  return {
    ...commands(guard),
    ...referenceActions(
      () => current,
      guard,
      (fn) => {
        guard();
        preparing = true;
        try {
          return fn();
        } finally {
          preparing = false;
        }
      },
      (revision, writes, formats, layout) =>
        prepare(revision, writes, "history", formats, layout),
      (changes, insertion, coordinates, check) => {
        protections.set(changes, { insertion, coordinates, check });
        return publish(changes, "apply");
      },
    ),
    subscribeChanges(listener) {
      guard();
      const off = feed.subscribeChanges(listener);
      return () => {
        guard();
        off();
      };
    },
    getChangeRevision,
    preview(request) {
      guard();
      return transactions.preview(request);
    },
    commit(id) {
      guard();
      return transactions.commit(id);
    },
    cancelPreview(id) {
      guard();
      transactions.cancelPreview(id);
    },
    registerValidator(validate) {
      guard();
      const rule: WorkbookValidator = (
        changes,
        book,
        formats,
        layout,
        next,
        tables,
      ) => validate(changes, book, formats, layout, next, tables);
      rules.add(rule);
      return () => {
        guard();
        rules.delete(rule);
      };
    },
    getWorkbook: () => current,
    getStructureRevision: () => structureRevision,
    subscribe(listener) {
      guard();
      listeners.add(listener);
      return () => {
        guard();
        listeners.delete(listener);
      };
    },
    canUndo: () => past.length > 0,
    canRedo: () => future.length > 0,
    history: () =>
      Object.freeze({
        undo: past.length,
        redo: future.length,
        cells: retained(),
      }),
    undo() {
      guard();
      const last = past.at(-1);
      if (!last) return false;
      // Revalidate the inverse before moving either stack, including newly installed rules.
      const inverse = last.map((change) => ({
        ...change,
        value: change.previous,
      }));
      const changes = prepare(
        current.revision,
        inverse,
        "history",
        formatting.get(last)?.previous,
        layouts.get(last)?.previous,
        conditions.get(last)?.previous,
        tableHistory.get(last)?.previous,
      );
      const hooks = protections.get(last);
      if (hooks) {
        recheck(last);
        protections.set(changes, hooks);
      }
      publish(changes, "undo");
      return true;
    },
    redo() {
      guard();
      const next = future.at(-1);
      if (!next) return false;
      const changes = prepare(
        current.revision,
        next,
        "history",
        formatting.get(next)?.value,
        layouts.get(next)?.value,
        conditions.get(next)?.value,
        tableHistory.get(next)?.value,
      );
      const hooks = protections.get(next);
      if (hooks) {
        recheck(next);
        protections.set(changes, hooks);
      }
      publish(changes, "redo");
      return true;
    },
    defineTable: (revision, input) =>
      changeTable(revision, () => define(current, input)),
    appendTable: (revision, name, values) =>
      changeTable(revision, () => append(current, name, values)),
    setConditions(baseRevision, input) {
      guard();
      preparing = true;
      let batch: Batch;
      try {
        batch = validate(
          baseRevision,
          [],
          "history",
          undefined,
          undefined,
          checkConditions(current, input),
        );
      } finally {
        preparing = false;
      }
      return publish(batch, "apply");
    },
    applyLayout(baseRevision, edits) {
      guard();
      preparing = true;
      let batch: Batch;
      try {
        batch = validate(
          baseRevision,
          [],
          "history",
          undefined,
          patchLayout(current, edits),
        );
      } finally {
        preparing = false;
      }
      return publish(batch, "apply");
    },
    applyFormats(baseRevision, ranges) {
      guard();
      if (baseRevision !== current.revision)
        throw Error("Stale workbook revision");
      let batch: Batch;
      preparing = true;
      try {
        batch = validate(
          baseRevision,
          [],
          "history",
          patchFormats(current, ranges),
        );
      } finally {
        preparing = false;
      }
      return publish(batch, "apply");
    },
    applyFormulas(baseRevision, writes) {
      guard();
      preparing = true;
      const replacements: Replacement[] = [];
      try {
        const size = writes.length;
        if (
          !Array.isArray(writes) ||
          !Number.isSafeInteger(size) ||
          size < 0 ||
          size > 100000
        )
          throw RangeError("Invalid formula batch");
        for (let i = 0; i < size; i++) {
          const w = writes[i];
          const { row, column, sheetId, formula } = w;
          if (
            !Object.hasOwn(w, "formula") ||
            (formula !== undefined &&
              (typeof formula !== "string" || parseFormula(formula).problem))
          )
            throw TypeError("Expected supported formula source");
          replacements.push({
            row,
            column,
            sheetId,
            value:
              formula === undefined ? undefined : Object.freeze({ formula }),
          });
        }
      } finally {
        preparing = false;
      }
      return publish(prepare(baseRevision, replacements, "formula"), "apply");
    },
    apply(baseRevision, writes) {
      return publish(prepare(baseRevision, writes), "apply");
    },
  };
}
