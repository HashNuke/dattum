import {
  dependencyTools,
  cellArea,
  type Owner,
  type DependencyAccess,
} from "./dependencies.js";
import { spatial } from "./spatial.js";
import { parseFormula } from "@dattum/formulas";
import { error, evaluate, type Value } from "./evaluate.js";
import { resolve, type Area } from "@dattum/formulas/operations";
import type { FormulaCell } from "@dattum/formulas";
import type { WorkbookEditor } from "./transactions.js";
import { storedCells, readStoredCell } from "./workbook.js";

function key(c: FormulaCell) {
  return JSON.stringify([c.sheetId, c.row, c.column]);
}
function point(a: Area) {
  return { row: a.top, column: a.left, sheetId: a.sheetId };
}

/** Calculate with the current committed workbook. Computed scalars stay outside stored
 * source and imported caches. Release this observer when the host closes the workbook.
 */
export function createCalculation(editor: WorkbookEditor) {
  let book = editor.getWorkbook(),
    disposed = false,
    evaluated = 0;
  const watchers = new Set<() => void>();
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
    const sheet = book.sheets.find((s) => s.id === at.sheetId)!;
    const value = readStoredCell(sheet, at);
    if (typeof value === "object" && "formula" in value) {
      const owner = { at, parsed: parseFormula(value.formula), runtime: [] };
      owners.set(id, owner);
      connect(owner, true);
    }
  }
  function scalar(at: FormulaCell) {
    const sheet = book.sheets.find((s) => s.id === at.sheetId);
    if (!sheet) throw RangeError("Unknown worksheet");
    const value = readStoredCell(sheet, at);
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
      for (const { row, column, value } of storedCells(sheet)) {
        if (typeof value === "object" && "formula" in value)
          update({ sheetId: sheet.id, row, column });
      }
    run(owners.keys());
  }
  rebuild();
  const stop = editor.subscribeChanges((batch) => {
    const next = editor.getWorkbook();
    if (next.revision === book.revision) return;
    if (
      next.revision !== book.revision + 1 ||
      batch.revision !== next.revision
    ) {
      book = next;
      rebuild();
      return;
    }
    book = next;
    if (batch.sheet) {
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
    for (const c of batch.changes)
      if ("sheetId" in c && c.sheetId !== undefined)
        mark({ sheetId: c.sheetId, row: c.row, column: c.column });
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
  });
  function ensure() {
    if (disposed) throw Error("Calculation disposed");
    // Earlier change listeners can synchronously ask for the new revision.
    if (book !== editor.getWorkbook()) {
      book = editor.getWorkbook();
      rebuild();
    }
  }
  return {
    /** Open a revision-bound dependency inspector. Supply an access policy before exposing it to a restricted client. */
    dependencies(access?: DependencyAccess) {
      ensure();
      return dependencyTools(
        editor,
        owners,
        () => {
          ensure();
          return book;
        },
        watchers,
        access,
      );
    },
    /** Read the calculated value or an error. Empty source coordinates return undefined. */
    read(at: FormulaCell) {
      ensure();
      return scalar(at);
    },
    /** Inspect the number of formula owners evaluated on the latest revision. */
    stats() {
      ensure();
      return { revision: book.revision, evaluated, formulas: owners.size };
    },
    /** Recompute the entire snapshot and replace incremental results. */
    rebuild() {
      ensure();
      rebuild();
    },
    /** Detach the change subscription. */
    dispose() {
      if (!disposed) {
        stop();
        for (const release of watchers) release();
        watchers.clear();
        disposed = true;
        owners.clear();
        cache.clear();
        points.clear();
        ranges.clear();
        search = undefined;
      }
    },
  };
}
/** A calculation observer sharing one workbook editor's revision history. */
export type Calculation = ReturnType<typeof createCalculation>;
