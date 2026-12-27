import { freeze } from "./immutable.js";
import type { StoredValue } from "./workbook.js";
import type { Cell, Field } from "./index.js";
import type { StrictColumn } from "./schema.js";

/** Worksheet coordinates (sheetId absent on a standalone sheet) or stable field identity. */
export type ChangeTarget = (Cell & Readonly<{ sheetId?: string }>) | Field;
/** A canonical stored value transition. Undefined is an absent cell. */
export type ValueChange = ChangeTarget &
  Readonly<{
    previous: StoredValue | null | undefined;
    value: StoredValue | null | undefined;
  }>;
/** A worksheet change without synthetic cell edits. The index refers to
 * the complete workbook, including hidden sheets. Removal only occurs when
 * undoing the creation of a blank sheet. Handle all three actions explicitly.
 * @example
 * if (delta.action === "visibility") console.log(delta.id, delta.previous, delta.value);
 */
export type SheetDelta = Readonly<
  {
    /** Stable internal identifier, independent of the display name. */
    id: string;
    /** Case-insensitively unique display name. */
    name: string;
    /** Zero-based physical worksheet position. */
    index: number;
  } & (
    | { action: "add" | "remove" }
    | {
        action: "visibility";
        previous: "visible" | "hidden";
        value: "visible" | "hidden";
      }
  )
>;
/** A committed local change. Sort, focus, previews and drafts never create events. */
export type ChangeSet = Readonly<{
  revision: number;
  /** An entry can change a scalar type. Formula entry can also replace or remove stored source. */
  origin: "apply" | "entry" | "formula-entry" | "undo" | "redo" | "schema";
  transactionId?: string;
  changes: readonly ValueChange[];
  /** A sheet addition, removal or visibility edit emits this delta without cell changes. */
  sheet?: SheetDelta;
  tables?: Readonly<{
    previous: import("./tables.js").Tables;
    value: import("./tables.js").Tables;
  }>;
  conditions?: Readonly<{
    previous: import("./conditions.js").Conditions;
    value: import("./conditions.js").Conditions;
  }>;
  layout?: Readonly<{
    previous: import("./layout.js").Layout;
    value: import("./layout.js").Layout;
  }>;
  formatting?: Readonly<{
    previous: import("./styles.js").Formats;
    value: import("./styles.js").Formats;
  }>;
  schema?: Readonly<{
    previous: readonly StrictColumn[];
    value: readonly StrictColumn[];
  }>;
}>;
/** Subscription surface for trusted host plugins with access to the editor's data. */
export interface ChangeSource {
  /** Current data revision, independent of selection and sorting. */
  getChangeRevision(): number;
  /** Observe immutable commits in revision order. Returns idempotent cleanup.
   * Only register consumers authorized to see the editor's previous and current values.
   */
  subscribeChanges(listener: (batch: ChangeSet) => void): () => void;
}

// Host callbacks that allow duplicate registrations provide their own
// wrapper. Only editor subscriptions guard both registration and cleanup.
export function listen<T>(targets: Set<T>, target: T, guard?: () => void) {
  guard?.();
  targets.add(target);
  return () => {
    guard?.();
    targets.delete(target);
  };
}

// Capture recipients at commit time. A listener may synchronously perform
// another edit. Deliver it only after all observers have seen this revision.
export function changeFeed(
  reconcile?: (delta: SheetDelta) => void,
  guard?: () => void,
) {
  const listeners = new Set<(e: ChangeSet) => void>();
  const queue: { event: ChangeSet; targets: typeof listeners }[] = [];
  let delivering = false;
  function subscribeChanges(listener: (e: ChangeSet) => void) {
    const target = (e: ChangeSet) => listener(e);
    return listen(listeners, target, guard);
  }
  function emit(batch: ChangeSet) {
    if (!listeners.size && !batch.sheet) return;
    const event = freeze({
      ...batch,
      changes: freeze(batch.changes.map((c) => freeze(c))),
      schema: batch.schema && freeze(batch.schema),
    });
    queue.push({ event, targets: new Set(listeners) });
    const nested = delivering;
    delivering = true;
    try {
      // The exact roster transition belongs to the current revision, even
      // when a consumer is still receiving a previous event. Reserve this
      // event's queue position first so follow-up edits stay ordered.
      if (event.sheet) reconcile?.(event.sheet);
      if (nested) return;
      for (const { event, targets } of queue)
        for (const listener of targets) {
          if (!listeners.has(listener)) continue;
          try {
            listener(event);
          } catch {
            console.error("Change subscriber failed");
          }
        }
    } finally {
      if (!nested) {
        queue.length = 0;
        delivering = false;
      }
    }
  }
  return { subscribeChanges, emit, active: () => listeners.size > 0 };
}
