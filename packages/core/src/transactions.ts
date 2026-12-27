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
import {
  structuralWriteLimit,
  referenceActions,
  type ReferenceActions,
} from "./structural.js";
import { parseFormula } from "./expression.js";
import { writable } from "./formatters.js";
import {
  changeFeed,
  type ChangeSet,
  type ChangeSource,
  type SheetDelta,
} from "./changes.js";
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
  createWorkbook,
  ownWorkbook,
  sealWorkbook,
  sheetById,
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
  sheet?: SheetDelta,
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
  /** Monotonic generation for invalidating coordinate-bound integrations after row, column, worksheet or table changes, including undo and redo. */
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
    references<T>(
      factory: (...args: Parameters<typeof referenceActions>) => T,
    ): T;
    appendSheet(base: number, sheet: SheetDelta): number;
    replace(base: number, writes: readonly Replacement[]): number;
  };
type WriteMode = "scalar" | "entry" | "formula" | "formula-entry" | "history";
export function workbookEditor(
  initial: Workbook,
  attach?: (entry: EntryActions) => void,
  reconcile?: (delta: SheetDelta) => void,
): WorkbookEditor {
  let current = ownWorkbook(initial);
  const feed = changeFeed(reconcile);
  type Batch = readonly CellChange[];
  // Tie sparse before/after metadata to the same history entry as its cell changes.
  type Metadata = Pick<
    ChangeSet,
    "formatting" | "layout" | "conditions" | "tables" | "sheet"
  >;
  const metadata = new WeakMap<Batch, Metadata>();
  function difference<T>(previous: T, value?: T) {
    if (value && JSON.stringify(previous) !== JSON.stringify(value))
      return Object.freeze({ previous, value });
  }
  let structureRevision = 0;
  const protections = new WeakMap<
    Batch,
    { structural: boolean; coordinates: number; check: () => void }
  >();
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
  // Hold the same guard through caller-owned input reads and validation.
  // Publish only after releasing it so listeners can submit the next write.
  function protectedRead<T>(read: () => T) {
    guard();
    preparing = true;
    try {
      return read();
    } finally {
      preparing = false;
    }
  }
  function prepare(...args: Parameters<typeof validate>) {
    return protectedRead(() => validate(...args));
  }
  function validate(
    baseRevision: number,
    writes: readonly Replacement[],
    mode: WriteMode = "scalar",
    formats?: Formats,
    layout?: Layout,
    next?: Conditions,
    tables?: Tables,
    sheetDelta?: SheetDelta,
  ): Batch {
    const indices: number[] = [];
    if (baseRevision !== current.revision)
      throw new Rejection({
        code: "stale",
        field: "baseRevision",
        message: "Stale workbook revision",
      });
    const maxWrites = mode === "history" ? structuralWriteLimit : 100000;
    if (writes.length > maxWrites)
      throw RangeError("At most " + maxWrites + " writes");
    const geometryBook = layout ? { ...current, layout } : current;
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
      const sheet = sheetById(current, sheetId);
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
      const merged = mergeAt(geometryBook, {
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
          mode === "formula" &&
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
    const formatting = difference(current.formats ?? emptyFormats, formats);
    const geometry = difference(current.layout ?? emptyLayout, layout);
    const conditions = difference(current.conditions ?? emptyConditions, next);
    if (formatting || geometry || conditions || tables || sheetDelta)
      metadata.set(changes, {
        ...(sheetDelta && { sheet: sheetDelta }),
        ...(formatting && { formatting }),
        ...(geometry && { layout: geometry }),
        ...(conditions && { conditions }),
        ...(tables && {
          tables: Object.freeze({
            previous: current.tables ?? emptyTables,
            value: tables,
          }),
        }),
      });
    const changed = changes.length || metadata.has(changes);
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
          sheetDelta,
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
  // Check freshness before reading host-owned metadata. Table changes can
  // also include a value batch and use the same validation and history path.
  function changeMetadata(
    revision: number,
    plan: () => {
      tables?: Tables;
      writes?: readonly Replacement[];
      formats?: Formats;
      layout?: Layout;
      conditions?: Conditions;
    },
  ) {
    const batch = protectedRead(() => {
      if (revision !== current.revision) throw Error("Stale workbook revision");
      const { tables, writes = [], formats, layout, conditions } = plan();
      return validate(
        revision,
        writes,
        "history",
        formats,
        layout,
        conditions,
        tables,
      );
    });
    return publish(batch, "apply");
  }
  function publish(
    changes: Batch,
    kind: "apply" | "entry" | "formula-entry" | "undo" | "redo",
    accept?: (revision: number) => void,
    transactionId?: string,
  ) {
    const extra = metadata.get(changes);
    if (!changes.length && !extra) {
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
    // Only the private authored writer and its LIFO history can change
    // the roster. All edits to the new sheet must be undone before removal.
    const delta = extra?.sheet;
    if (delta) {
      if (delta.action === "add")
        sheets.push(createWorkbook([delta]).sheets[0]);
      else sheets.pop();
    }
    const revision = current.revision + 1;
    current = sealWorkbook({
      ...current,
      ...(extra?.formatting && { formats: extra.formatting.value }),
      ...(extra?.layout && { layout: extra.layout.value }),
      ...(extra?.conditions && { conditions: extra.conditions.value }),
      ...(extra?.tables && { tables: extra.tables.value }),
      revision,
      sheets: Object.freeze(sheets),
    });
    if (delta || extra?.tables || protections.get(changes)?.structural)
      structureRevision++;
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
      ...extra,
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
  function replay(direction: "undo" | "redo") {
    guard();
    const undo = direction === "undo";
    const item = (undo ? past : future).at(-1);
    if (!item) return false;

    // Revalidate the whole batch against current rules before moving either stack.
    const writes = undo
      ? item.map((change) => ({ ...change, value: change.previous }))
      : item;
    const extra = metadata.get(item);
    const key = undo ? "previous" : "value";
    const changes = prepare(
      current.revision,
      writes,
      "history",
      extra?.formatting?.[key],
      extra?.layout?.[key],
      extra?.conditions?.[key],
      extra?.tables?.[key],
      undo && extra?.sheet
        ? Object.freeze({ ...extra.sheet, action: "remove" as const })
        : extra?.sheet,
    );
    const hooks = protections.get(item);
    if (hooks) {
      protectedRead(hooks.check);
      protections.set(changes, hooks);
    }
    publish(changes, direction);
    return true;
  }
  // Keep entry and version-one proposal IDs and receipts in separate caches.
  function proposals(origin: "apply" | "entry"): Transactions {
    return localTransactions(
      guard,
      (base, writes) =>
        prepare(base, writes, origin === "entry" ? "entry" : "scalar"),
      (batch, accept, id) => publish(batch, origin, accept, id),
    );
  }
  // Private worksheet commands get an isolated review slot so they cannot
  // consume the application's pending public preview.
  // Inject the planner through the private entry capability. Minimal editors
  // only import the public insertion and retargeting planner.
  function references<T>(
    factory: (...args: Parameters<typeof referenceActions>) => T,
  ) {
    return factory(
      () => current,
      guard,
      protectedRead,
      (revision, writes, formats, layout) =>
        prepare(revision, writes, "history", formats, layout),
      (changes, structural, coordinates, check) => {
        protections.set(changes, { structural, coordinates, check });
        return publish(changes, "apply");
      },
    );
  }
  attach?.({
    references,
    appendSheet: (base, sheet) =>
      publish(
        prepare(
          base,
          [],
          "history",
          undefined,
          undefined,
          undefined,
          undefined,
          sheet,
        ),
        "apply",
      ),
    ...proposals("entry"),
    replace: (base, writes) =>
      publish(prepare(base, writes, "formula-entry"), "formula-entry"),
    apply: (base, writes) => publish(prepare(base, writes, "entry"), "entry"),
  });
  return {
    ...proposals("apply"),
    ...commands(guard),
    ...references(referenceActions),
    subscribeChanges(listener) {
      guard();
      const off = feed.subscribeChanges(listener);
      return () => {
        guard();
        off();
      };
    },
    getChangeRevision,
    registerValidator(validate) {
      guard();
      const rule: WorkbookValidator = (...args) => validate(...args);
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
    undo: () => replay("undo"),
    redo: () => replay("redo"),
    defineTable: (revision, input) =>
      changeMetadata(revision, () => define(current, input)),
    appendTable: (revision, name, values) =>
      changeMetadata(revision, () => append(current, name, values)),
    setConditions: (revision, input) =>
      changeMetadata(revision, () => ({
        conditions: checkConditions(current, input),
      })),
    applyLayout: (revision, edits) =>
      changeMetadata(revision, () => ({ layout: patchLayout(current, edits) })),
    applyFormats: (revision, ranges) =>
      changeMetadata(revision, () => ({
        formats: patchFormats(current, ranges),
      })),
    applyFormulas(baseRevision, writes) {
      const batch = protectedRead(() => {
        const replacements: Replacement[] = [];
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
        return validate(baseRevision, replacements, "formula");
      });
      return publish(batch, "apply");
    },
    apply(baseRevision, writes) {
      return publish(prepare(baseRevision, writes), "apply");
    },
  };
}
