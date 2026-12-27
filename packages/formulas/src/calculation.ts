import {
  dependencyTools,
  cellArea,
  type Owner,
  type DependencyAccess,
} from "./dependencies.js";
import { spatial } from "./spatial.js";
import { parseFormula } from "./expression.js";
import { error, evaluate, type Value } from "./evaluate.js";
import { resolve, type Area, type FormulaCell } from "./references.js";
import { checkPosition, type Scalar } from "./values.js";
import {
  rosterChange,
  sheetIndex,
  type FormulaChange,
  type FormulaSource,
  type FormulaSnapshot,
} from "./source.js";

function key(c: FormulaCell) {
  return JSON.stringify([c.sheetId, c.row, c.column]);
}
function point(a: Area) {
  return { row: a.top, column: a.left, sheetId: a.sheetId };
}

/**
 * Evaluate a static snapshot or follow a trusted live source. Calculation uses
 * stored formulas, never the imported result cache. Results remain outside
 * the source. Call dispose() when finished, including for a live subscription.
 * @throws Error if identities or revisions are inconsistent, or a host fails
 * while reading. After a read failure, the next access retries a full scan.
 * @example
 * const sheet = createFormulaSheet({id:"s",name:"Sales",cells:[
 *   {row:0,column:0,value:3}, {row:0,column:1,value:{formula:"A1*2"}},
 * ]});
 * const engine = createFormulaEngine({revision:0, sheets:[sheet]});
 * const six = engine.read({sheetId:"s",row:0,column:1});
 * engine.dispose();
 */
export function createFormulaEngine(source: FormulaSource | FormulaSnapshot) {
  const { owners, watch, snapshot, read, stats, rebuild, dispose } =
    observe(source);
  return {
    /** Return the calculated value or error. Blank coordinates return undefined. */
    read,
    /** Report the revision, formula count and evaluation count for the last change. */
    stats,
    /** Rescan the current snapshot and replace incremental results. */
    rebuild,
    /** Stop listening, cancel watches and detach from the underlying sheets. */
    dispose,
    /** Open a revision-bound dependency inspector. Supply an access policy before exposing it to a restricted client. */
    dependencies(access?: DependencyAccess) {
      snapshot();
      return dependencyTools(owners, snapshot, watch, access);
    },
  };
}

/**
 * Read calculated values without the dependency query API. Hosts that only
 * aggregate values, including XLSX table exports, can omit the inspector from
 * their bundle. Reads and disposal follow createFormulaEngine.
 * @example
 * const reader = createFormulaReader(snapshot);
 * try { return reader.read({sheetId:"sales",row:0,column:3}); }
 * finally { reader.dispose(); }
 */
export function createFormulaReader(source: FormulaSource | FormulaSnapshot) {
  const { read, dispose } = observe(source);
  return {
    /** Read a computed scalar, a spreadsheet error or undefined for a blank cell. */
    read,
    /** Detach this reader from the source. Safe to call more than once. */
    dispose,
  };
}

// Keep incremental evaluation shared. Only the full engine above references
// dependencyTools, so a bundler can drop its paging and reverse search logic.
function observe(source: FormulaSource | FormulaSnapshot) {
  let live = "getSnapshot" in source ? source : undefined;
  let book = "getSnapshot" in source ? source.getSnapshot() : source;
  let sheets: ReturnType<typeof sheetIndex>;
  let valid = false,
    busy = false,
    disposed = false,
    evaluated = 0;
  // The returned unsubscribe handle retains only a key. Even a retained
  // handle must release the listener and its closure when this engine closes.
  const watchers = new Map<symbol, { notify: () => void; off?: () => void }>();
  function cancel(key: symbol) {
    const off = watchers.get(key)?.off;
    watchers.delete(key);
    off?.();
  }
  function watch(listener: (active: () => boolean) => void) {
    const key = Symbol();
    const active = () => watchers.has(key);
    const notify = () => {
      if (active()) listener(active);
    };
    const off = live?.subscribeAfterCommit?.(notify);
    if (disposed) {
      off?.();
      throw Error("Calculation disposed");
    }
    watchers.set(key, { notify, off });
    return cancel.bind(undefined, key);
  }
  const owners = new Map<string, Owner>();
  const points = new Map<string, Set<string>>(),
    ranges = new Map<string, Area[]>();
  type Span = { area: Area; id: string };
  let search: ReturnType<typeof spatial<Span>> | undefined;
  function* spans() {
    for (const [id, list] of ranges)
      for (const area of list) yield { area, id };
  }
  const cache = new Map<string, Value>();
  function connect(owner: Owner, include: boolean) {
    const id = key(owner.at);
    const spans: Area[] = [];
    for (const a of [
      ...owner.parsed.references.map((r) => resolve(book, owner.at.sheetId, r)),
      ...owner.runtime,
    ]) {
      if (!a) continue;
      if (a.top === a.bottom && a.left === a.right) {
        const id2 = key(point(a));
        const set = points.get(id2) ?? new Set<string>();
        if (include) {
          set.add(id);
          points.set(id2, set);
        } else {
          set.delete(id);
          if (!set.size) points.delete(id2);
        }
      } else spans.push(a);
    }
    if (spans.length || ranges.has(id)) search = undefined;
    if (include && spans.length) ranges.set(id, spans);
    else ranges.delete(id);
  }
  function update(at: FormulaCell) {
    const id = key(at),
      prior = owners.get(id);
    if (prior) {
      connect(prior, false);
      owners.delete(id);
    }
    const sheet = sheets.get(at.sheetId)!;
    const value = sheet.read(at);
    if (typeof value === "object" && "formula" in value) {
      const owner = { at, parsed: parseFormula(value.formula), runtime: [] };
      owners.set(id, owner);
      connect(owner, true);
    }
  }
  function scalar(at: FormulaCell) {
    const sheet = sheets.get(at.sheetId);
    if (!sheet) throw RangeError("Unknown worksheet");
    const value = sheet.read(at);
    if (typeof value === "object" && "formula" in value)
      return cache.get(key(at));
    return value;
  }
  function run(dirty: Iterable<string>) {
    evaluated = 0;
    type Frame = {
      id: string;
      owner: Owner;
      task: ReturnType<typeof evaluate>;
      runtime: Area[];
    };
    const stack: Frame[] = [],
      active = new Set<string>();
    function push(id: string, owner: Owner) {
      evaluated++;
      const runtime: Area[] = [];
      if (!owner.parsed.tree || owner.parsed.problem) {
        cache.set(
          id,
          error(owner.parsed.problem === "limit" ? "#LIMIT!" : "#NAME?"),
        );
        return;
      }
      const task = evaluate(owner.parsed.tree, {
        book,
        sheetId: owner.at.sheetId,
        runtime: (a) => runtime.push(a),
        remaining: 1000000,
      });
      stack.push({ id, owner, task, runtime });
      active.add(id);
    }
    for (const root of dirty) {
      const owner = owners.get(root);
      if (!owner || cache.has(root)) continue;
      push(root, owner);
      let input: Value;
      while (stack.length) {
        const frame = stack[stack.length - 1];
        const next = frame.task.next(input);
        if (next.done) {
          input = next.value ?? 0;
          cache.set(frame.id, input);
          if (frame.runtime.length || frame.owner.runtime.length) {
            connect(frame.owner, false);
            frame.owner.runtime = frame.runtime;
            connect(frame.owner, true);
          }
          active.delete(frame.id);
          stack.pop();
          continue;
        }
        const id = key(next.value),
          child = owners.get(id);
        if (active.has(id)) input = error("#CYCLE!");
        else if (!child) input = scalar(next.value);
        else {
          if (!cache.has(id)) push(id, child);
          input = cache.get(id);
        }
      }
    }
  }
  function clearEdges() {
    cache.clear();
    points.clear();
    ranges.clear();
    search = undefined;
  }
  function rebuild() {
    owners.clear();
    clearEdges();
    for (const sheet of book.sheets)
      for (const { row, column, value } of sheet.cells()) {
        if (typeof value === "object" && "formula" in value)
          update({ sheetId: sheet.id, row, column });
      }
    run(owners.keys());
  }
  function refresh(previous: FormulaSnapshot, changes: readonly FormulaCell[]) {
    const roster = rosterChange(previous, book);
    if (roster === "rebuild" || (roster === "blank" && changes.length))
      return rebuild();
    if (roster === "blank") {
      // A previously unresolved name has no incoming edge to mark dirty.
      // Only a blank sheet can enter or leave, so reuse all parsed owners
      // and reconnect against the new names without scanning scalar cells.
      clearEdges();
      for (const owner of owners.values()) {
        owner.runtime = [];
        connect(owner, true);
      }
      run(owners.keys());
      return;
    }
    const queue: FormulaCell[] = [];
    const dirty = new Set<string>();
    function mark(at: FormulaCell) {
      const id = key(at);
      if (dirty.has(id)) return;
      dirty.add(id);
      queue.push(at);
      cache.delete(id);
    }
    for (const change of changes) {
      if (!change) return rebuild();
      const { sheetId, row, column } = change;
      if (!sheets.has(sheetId)) return rebuild();
      try {
        checkPosition({ row, column });
      } catch {
        return rebuild();
      }
      mark({ sheetId, row, column });
    }
    // Follow the old graph before replacing edges. Every edited owner is itself dirty.
    const changed = queue.length;
    for (const at of queue) {
      for (const consumer of points.get(key(at)) ?? [])
        mark(owners.get(consumer)!.at);
      if (ranges.size) {
        search ??= spatial(spans());
        for (const { id } of search(cellArea(at))) mark(owners.get(id)!.at);
      }
    }
    for (let i = 0; i < changed; i++) update(queue[i]);
    run(dirty);
  }
  // An event may arrive after an earlier listener has already forced a read.
  // Never reuse a graph that was only half updated when a host iterator threw.
  function synchronize(change?: FormulaChange, force = false) {
    if (disposed) throw Error("Calculation disposed");
    if (busy) throw Error("Reentrant calculation");
    busy = true;
    try {
      const next = live ? live.getSnapshot() : book;
      if (disposed) throw Error("Calculation disposed");
      if (book === next && valid && !force) return;
      if (book && next !== book && next.revision <= book.revision)
        throw Error("Expected a newer snapshot revision");
      const prior = book;
      const incremental =
        valid &&
        !force &&
        prior &&
        change?.revision === next.revision &&
        next.revision === prior.revision + 1;
      valid = false;
      sheets = sheetIndex(next);
      book = next;
      if (!incremental || !Array.isArray(change?.changes)) rebuild();
      else refresh(prior, change.changes);
      if (disposed) throw Error("Calculation disposed");
      valid = true;
    } catch (error) {
      valid = false;
      throw error;
    } finally {
      busy = false;
    }
  }
  function ensure() {
    synchronize();
  }
  ensure();
  let stop = live?.subscribe((change) => {
    if (disposed) return;
    synchronize(change);
    // Notify only after the new graph is ready. A failing observer must not
    // prevent the others from following the same committed revision.
    if (!watchers.size || live?.subscribeAfterCommit) return;
    const failures: unknown[] = [];
    for (const { notify } of [...watchers.values()]) {
      try {
        notify();
      } catch (error) {
        failures.push(error);
      }
    }
    if (failures.length)
      throw new AggregateError(failures, "Dependency observer failed");
  });
  return {
    owners,
    watch,
    snapshot() {
      ensure();
      return book;
    },
    /** Read the calculated value or an error. Empty source coordinates return undefined. */
    read({ sheetId, row, column }: FormulaCell): Scalar | undefined {
      ensure();
      checkPosition({ row, column });
      // Custom hosts also run code when reading an ordinary scalar outside
      // evaluation. Apply the same reentrancy and retry rules on this path.
      busy = true;
      try {
        const result = scalar({ sheetId, row, column });
        if (disposed) throw Error("Calculation disposed");
        return result;
      } catch (error) {
        valid = false;
        throw error;
      } finally {
        busy = false;
      }
    },
    /** Inspect the number of formula owners evaluated on the latest revision. */
    stats() {
      ensure();
      return { revision: book.revision, evaluated, formulas: owners.size };
    },
    /** Recompute the entire snapshot and replace incremental results. */
    rebuild() {
      synchronize(undefined, true);
    },
    /** Detach the change subscription. */
    dispose() {
      if (!disposed) {
        disposed = true;
        const releases = [...watchers.values()].map((item) => item.off);
        releases.push(stop);
        watchers.clear();
        // A toolbar can retain a disposed handle. Do not retain the host or
        // its worksheet storage after all subscriptions have been released.
        live = undefined;
        stop = undefined;
        book = { revision: 0, sheets: [] };
        owners.clear();
        cache.clear();
        points.clear();
        ranges.clear();
        search = undefined;
        sheets.clear();
        const failures: unknown[] = [];
        for (const release of releases) {
          try {
            release?.();
          } catch (error) {
            failures.push(error);
          }
        }
        if (failures.length)
          throw new AggregateError(failures, "Calculation cleanup failed");
      }
    },
  };
}
/** A calculation and dependency observer for one static or live source. */
export type Calculation = ReturnType<typeof createFormulaEngine>;
