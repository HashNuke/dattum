import { expect, it, vi } from "vitest";
import {
  createFormulaEngine,
  createFormulaSheet,
  type FormulaChange,
  type FormulaSheet,
  type FormulaSnapshot,
  type StoredCell,
  type StoredValue,
} from "@dattum/formulas";

const at = (column: number, row = 0, sheetId = "s") => ({
  column,
  row,
  sheetId,
});
const cell = (column: number, value: StoredValue, row = 0) => ({
  column,
  row,
  value,
});
const sheet = (...cells: StoredCell[]) =>
  createFormulaSheet({ id: "s", name: "Sales", cells });
const book = (
  revision: number,
  ...sheets: FormulaSheet[]
): FormulaSnapshot => ({ revision, sheets });
const query = { sheetId: "s", area: "A1", limit: 40 };
function live(initial: FormulaSnapshot) {
  let current = initial;
  let notify: ((change: FormulaChange) => void) | undefined;
  const unsubscribe = vi.fn(() => {
    notify = undefined;
  });
  const subscribe = vi.fn((listener: (change: FormulaChange) => void) => {
    notify = listener;
    return unsubscribe;
  });
  const engine = createFormulaEngine({ getSnapshot: () => current, subscribe });
  return {
    engine,
    subscribe,
    unsubscribe,
    replace(next: FormulaSnapshot) {
      current = next;
    },
    emit(change: FormulaChange) {
      notify?.(change);
    },
  };
}

it("runs without a workbook, GUI, subscriptions or an imported cache", () => {
  const data = sheet(
    cell(0, 4),
    cell(0, 6, 1000000),
    cell(1, { formula: "SUM(A:A)", cached: 999 }),
    cell(2, { formula: "IF(B1>0,B1*2,1/0)" }),
    cell(3, { formula: "1/0" }),
    cell(4, { formula: "E1" }),
    cell(5, { formula: "XLOOKUP(A1,A:A,B:B)" }),
    cell(6, { formula: "Missing!A1" }),
    cell(7, "=A1"),
    cell(8, { formula: "A1+$B$1" }),
  );
  const engine = createFormulaEngine(book(0, data));
  expect(Array.from({ length: 10 }, (_, i) => engine.read(at(i)))).toEqual([
    4,
    10,
    20,
    { error: "#DIV/0!" },
    { error: "#CYCLE!" },
    { error: "#NAME?" },
    { error: "#REF!" },
    "=A1",
    14,
    undefined,
  ]);
  const deps = engine.dependencies();
  expect(deps.dependents({ ...query, revision: 0 }).incomplete).toBe(true);
  expect(deps.precedents(at(1), 0).matches[0].area).toEqual({
    sheetId: "s",
    left: 0,
    right: 0,
    top: 0,
    bottom: 1048575,
  });
  const denied = engine.dependencies({ version: () => 0, allow: () => false });
  expect(() => denied.dependents({ ...query, revision: 0 })).toThrow(
    /access denied/i,
  );
  expect(() => engine.read(at(0, 0, "unknown"))).toThrow(RangeError);
  engine.dispose();
  expect(() => engine.read(at(0))).toThrow(/disposed/i);
  expect(() => deps.dependents({ ...query, revision: 0 })).toThrow(/disposed/i);
});

it("tracks dynamic targets and refreshes observers after calculation with one subscription", () => {
  function make(revision: number, target: string, value = 4) {
    return book(
      revision,
      sheet(
        cell(0, 2),
        cell(1, value),
        cell(2, target),
        cell(3, { formula: "INDIRECT(C1)" }),
        cell(4, { formula: "D1+1" }),
        cell(5, { formula: "A1" }),
      ),
    );
  }
  const host = live(make(0, "A1"));
  const { engine } = host;
  const deps = engine.dependencies();
  const first = deps.dependents({ ...query, revision: 0, limit: 1 });
  expect(first.cursor).toBeTruthy();
  const seen: unknown[] = [];
  const stop = deps.watchDependents(query, ({ page, removed }) =>
    seen.push([page.revision, removed.length, engine.read(at(4))]),
  );
  expect(host.subscribe).toHaveBeenCalledOnce();
  host.replace(make(1, "B1"));
  host.emit({ revision: 1, changes: [at(2)] });
  expect(engine.stats()).toEqual({ formulas: 3, evaluated: 2, revision: 1 });
  expect(seen).toEqual([[1, 1, 5]]);
  expect(() =>
    deps.dependents({ ...query, revision: 1, limit: 1, cursor: first.cursor }),
  ).toThrow();
  expect(
    deps.precedents(at(3), 1).matches.find((m) => m.kind === "runtime")?.area
      .left,
  ).toBe(1);
  host.replace(make(2, "B1", 9));
  // Another observer reads before this engine receives the event.
  expect(engine.read(at(4))).toBe(10);
  host.emit({ revision: 2, changes: [at(1)] });
  host.emit({ revision: 2, changes: [at(1)] });
  expect(seen).toEqual([
    [1, 1, 5],
    [2, 0, 10],
  ]);
  stop();
  host.replace(make(3, "B1", 10));
  host.emit({ revision: 3, changes: [at(1)] });
  expect(seen).toHaveLength(2);
  expect(engine.read(at(4))).toBe(11);
  engine.dispose();
  engine.dispose();
  expect(host.unsubscribe).toHaveBeenCalledOnce();
});

it("uses full scans for missing, skipped or unaddressable edits and for roster changes", () => {
  const make = (value: number) =>
    sheet(
      cell(0, value),
      cell(1, { formula: "A1*2" }),
      cell(2, { formula: "New!B1" }),
    );
  const host = live(book(0, make(1)));
  const calc = host.engine;
  const verify = (value: number, change: FormulaChange) => {
    host.replace(book(value, make(value)));
    host.emit(change);
    expect(calc.read(at(1))).toBe(2 * value);
    expect(calc.stats().evaluated).toBe(2);
  };
  verify(1, { revision: 1 });
  verify(3, { revision: 3, changes: [] });
  verify(4, { revision: 4, changes: [at(0, 0, "absent")] });
  verify(5, { revision: 5, changes: [at(0, -1)] });
  verify(6, { revision: 5, changes: [] });
  host.replace(book(7, make(6)));
  host.emit({ revision: 7, changes: [] });
  expect(calc.stats().evaluated).toBe(0);
  const added = createFormulaSheet({
    id: "a",
    name: "New",
    cells: [cell(1, { formula: "Sales!B1+1" })],
  });
  host.replace(book(8, make(6), added));
  host.emit({ revision: 8, changes: [] });
  expect(calc.read(at(2))).toBe(13);
  expect(calc.stats().formulas).toBe(3);
  host.replace(book(9, make(6)));
  host.emit({ revision: 9, changes: [] });
  expect(calc.read(at(2))).toEqual({ error: "#REF!" });
  expect(calc.stats().formulas).toBe(2);
  calc.dispose();
});

it("reconnects a genuinely empty sheet without rescanning existing values", () => {
  const existing = sheet(cell(1, { formula: "New!A1+1" }));
  const cells = vi.fn(() => existing.cells());
  const original = { ...existing, cells };
  const host = live(book(0, original));
  expect(host.engine.read(at(1))).toEqual({ error: "#REF!" });
  const blank = createFormulaSheet({ id: "a", name: "New" });
  host.replace(book(1, original, blank));
  host.emit({ revision: 1, changes: [] });
  expect(host.engine.read(at(1))).toBe(1);
  host.replace(book(2, original));
  host.emit({ revision: 2, changes: [] });
  expect(host.engine.read(at(1))).toEqual({ error: "#REF!" });
  expect(cells).toHaveBeenCalledOnce();
  host.engine.dispose();
});

it("recovers from a throwing iterator or reentrant read without exposing partial results", () => {
  const first = sheet(cell(0, 1), cell(1, { formula: "A1+1" }));
  const next = sheet(cell(0, 7), cell(1, { formula: "A1+1" }));
  const host = live(book(0, first));
  let fail = true;
  const broken = {
    ...next,
    *cells() {
      yield cell(0, 7);
      if (fail) throw Error("offline");
      yield cell(1, { formula: "A1+1" });
    },
  };
  host.replace(book(1, broken));
  expect(() => host.emit({ revision: 1 })).toThrow("offline");
  expect(() => host.engine.read(at(1))).toThrow("offline");
  fail = false;
  expect(host.engine.read(at(1))).toBe(8);
  const reentrant = {
    ...next,
    read: vi
      .fn(next.read)
      .mockImplementationOnce(() => host.engine.read(at(1))),
  };
  host.replace(book(2, reentrant));
  expect(() => host.emit({ revision: 2, changes: [at(0)] })).toThrow(
    /reentrant/i,
  );
  expect(host.engine.read(at(1))).toBe(8);
  host.engine.dispose();
});

it("validates snapshot identities and preserves explicit incomplete coverage", () => {
  const input = sheet(cell(0, 2));
  const host = live(book(1, input));
  host.replace(book(1, input));
  expect(() => host.engine.stats()).toThrow(/revision/i);
  host.replace(book(0, input));
  expect(() => host.engine.stats()).toThrow(/revision/i);
  host.replace({ ...book(2, input), externalDependencies: true });
  expect(
    host.engine.dependencies().dependents({ ...query, revision: 2 }).incomplete,
  ).toBe(true);
  host.engine.dispose();
  for (const invalid of [
    book(0),
    book(-1, input),
    book(0, input, input),
    book(0, input, { ...input, id: "b", name: "sales" }),
  ])
    expect(() => createFormulaEngine(invalid)).toThrow();
});

it("can defer watches to a host's post-commit phase without deferring calculation", () => {
  const make = (revision: number) =>
    book(revision, sheet(cell(0, revision), cell(1, { formula: "A1+1" })));
  let current = make(0),
    after!: () => void,
    commit!: (batch: FormulaChange) => void;
  const off = vi.fn();
  const engine = createFormulaEngine({
    getSnapshot: () => current,
    subscribe(listener) {
      commit = listener;
      return () => {};
    },
    subscribeAfterCommit(listener) {
      after = listener;
      return off;
    },
  });
  const seen = vi.fn();
  const stop = engine.dependencies().watchDependents(query, seen);
  current = make(1);
  commit({ revision: 1, changes: [at(0)] });
  expect(engine.read(at(1))).toBe(2);
  expect(seen).not.toHaveBeenCalled();
  current = make(2);
  commit({ revision: 2, changes: [at(0)] });
  after();
  expect(seen).toHaveBeenCalledOnce();
  expect(seen.mock.calls[0][0].page.revision).toBe(2);
  engine.dispose();
  after();
  stop();
  expect(off).toHaveBeenCalledOnce();
});

it("keeps other dependency observers running if one fails", () => {
  const host = live(book(0, sheet(cell(0, 2))));
  const inspect = host.engine.dependencies();
  const seen = vi.fn();
  inspect.watchDependents(query, () => {
    throw Error("observer");
  });
  inspect.watchDependents(query, seen);
  host.replace(book(1, sheet(cell(0, 3))));
  expect(() => host.emit({ revision: 1, changes: [at(0)] })).toThrow(
    AggregateError,
  );
  expect(host.engine.read(at(0))).toBe(3);
  expect(seen).toHaveBeenCalledOnce();
  host.engine.dispose();
});

it("matches a fresh calculation and dependency lookup after each mixed edit", () => {
  const values: StoredValue[] = [
    1,
    3,
    "A1",
    { formula: "SUM(A1:B1)" },
    { formula: "INDIRECT(C1)" },
    { formula: "D1+E1" },
    { formula: "F1*2" },
  ];
  const snapshot = (revision: number) =>
    book(revision, sheet(...values.map((v, column) => cell(column, v))));
  const host = live(snapshot(0));
  const observer = host.engine.dependencies();
  let seed = 893;
  for (let revision = 1; revision <= 100; revision++) {
    seed = (seed * 16807) % 2147483647;
    const column = seed % 5;
    values[column] =
      column < 2
        ? seed % 17
        : column === 2
          ? ["A1", "B1", "F1"][seed % 3]
          : column === 3
            ? { formula: seed % 2 ? "SUM(A1:B1)" : "A1*B1" }
            : { formula: seed % 2 ? "INDIRECT(C1)" : "IF(A1=0,0,B1/A1)" };
    const next = snapshot(revision);
    host.replace(next);
    host.emit({ revision, changes: [at(column)] });
    const fresh = createFormulaEngine(next);
    for (let i = 0; i < values.length; i++)
      expect(host.engine.read(at(i))).toEqual(fresh.read(at(i)));
    const region = { ...query, revision, area: "A:B", downstream: true };
    const matches = (page: ReturnType<typeof observer.dependents>) =>
      page.matches.map((x) => [x.id, x.kind, x.area]).sort();
    expect(matches(observer.dependents(region))).toEqual(
      matches(fresh.dependencies().dependents(region)),
    );
    fresh.dispose();
  }
  host.engine.dispose();
});

it("keeps the same downstream witness when an edit leaves references unchanged", () => {
  function make(revision: number) {
    return book(
      revision,
      sheet(
        cell(0, 1),
        cell(1, { formula: "A1+" + revision }),
        cell(2, { formula: "A1+3" }),
        cell(3, { formula: "B1+C1" }),
      ),
    );
  }
  const host = live(make(0));
  const observer = host.engine.dependencies();
  const updates = vi.fn();
  const watched = { ...query, downstream: true };
  observer.watchDependents(watched, updates);
  const original = observer.dependents({ ...watched, revision: 0 });
  host.replace(make(1));
  host.emit({ revision: 1, changes: [at(1)] });
  const after = observer.dependents({ ...watched, revision: 1 });
  expect(after.matches).toEqual(original.matches);
  expect(updates.mock.calls[0][0]).toMatchObject({ added: [], removed: [] });
  host.engine.dispose();
});

it("guards direct reads from a custom host and reindexes after a failed read", () => {
  const base = sheet(cell(0, 3), cell(1, 5));
  const read = vi.fn(base.read),
    cells = vi.fn(base.cells);
  const calc = createFormulaEngine(book(0, { ...base, read, cells }));
  read.mockImplementationOnce(() => calc.read(at(1)));
  expect(() => calc.read(at(0))).toThrow(/reentrant/i);
  expect(calc.read(at(1))).toBe(5);
  expect(cells).toHaveBeenCalledTimes(2);
  read.mockImplementationOnce(() => {
    throw Error("host unavailable");
  });
  expect(() => calc.read(at(1))).toThrow("host unavailable");
  expect(calc.read(at(0))).toBe(3);
  expect(cells).toHaveBeenCalledTimes(3);
  calc.dispose();
});

it("cancels a watch immediately even if the policy stops it while reading", () => {
  const host = live(book(0, sheet(cell(0, 1), cell(1, { formula: "A1" }))));
  let cancel = false,
    stop = () => {};
  const deps = host.engine.dependencies({
    version: () => 0,
    allow: () => {
      if (cancel) stop();
      return true;
    },
  });
  const seen = vi.fn();
  stop = deps.watchDependents(query, seen);
  cancel = true;
  host.replace(book(1, sheet(cell(0, 3), cell(1, { formula: "A1" }))));
  host.emit({ revision: 1, changes: [at(0)] });
  expect(seen).not.toHaveBeenCalled();
  host.engine.dispose();
});

it("releases a host subscription if the engine closes during registration", () => {
  const initial = book(0, sheet());
  const release = vi.fn();
  let callback!: () => void;
  const calc = createFormulaEngine({
    getSnapshot: () => initial,
    subscribe: () => () => {},
    subscribeAfterCommit(notify) {
      callback = notify;
      calc.dispose();
      return release;
    },
  });
  expect(() => calc.dependencies().watchDependents(query, vi.fn())).toThrow(
    /disposed/i,
  );
  expect(release).toHaveBeenCalledOnce();
  expect(() => callback()).not.toThrow();
});

it("cannot return statistics if the host closes the engine while supplying a snapshot", () => {
  const initial = book(0, sheet(cell(0, { formula: "1+2" })));
  let close = false;
  const calc = createFormulaEngine({
    getSnapshot() {
      if (close) calc.dispose();
      return initial;
    },
    subscribe: () => () => {},
  });
  close = true;
  expect(() => calc.stats()).toThrow(/disposed/i);
  expect(() => calc.stats()).toThrow(/disposed/i);
});
