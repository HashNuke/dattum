import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createCalculation,
  parseAddress,
  readStoredCell,
  createFormulaTrace,
  type StoredValue,
} from "./src/index.js";
const at = (s: string) => ({ ...parseAddress(s), sheetId: "s" });
function setup() {
  const values: Record<string, StoredValue> = {
    A1: 2,
    A2: 3,
    A3: 4,
    B1: { formula: "$A$1+A1" },
    B2: { formula: "SUM(A1:A3)" },
    B3: { formula: "SUM(A:A)" },
    C1: { formula: "B1+1" },
    C2: "A1",
    C3: { formula: "INDIRECT(C2)" },
    D1: { formula: "1+2" },
    D2: { formula: "A1", cached: 2 },
    D3: { formula: 'INDIRECT("missing")' },
  };
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Object.entries(values).map(([s, value]) => ({
          ...at(s),
          value,
        })),
      },
      {
        id: "t",
        name: "Other sheet",
        cells: [{ ...at("A1"), value: { formula: "Sales!A1+1" } }],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const stored = (cell: string) =>
    readStoredCell(editor.getWorkbook().sheets[0], at(cell));
  return { editor, entry, p, stored };
}
it("traces exact static occurrences, ranges, observed reads, paths and cross-sheet hits", () => {
  const { p, editor } = setup();
  const trace = createFormulaTrace(p);
  const page = trace.read("dependents");
  expect(page.label).toBe("Sales!A1");
  expect(page.incomplete).toBe(true);
  expect(
    page.matches
      .filter((m) => m.editable)
      .map((m) => m.token)
      .sort(),
  ).toEqual(["$A$1", "A1"]);
  expect(page.matches.filter((m) => m.kind === "runtime")).toHaveLength(1);
  expect(page.matches.filter((m) => m.token?.includes(":"))).toHaveLength(2);
  expect(page.matches.find((m) => m.owner.column === 3)?.editable).toBe(false);
  const expanded = trace.read("dependents", true);
  const path = expanded.matches.find(
    (m) => m.owner.column === 2 && m.owner.row === 0,
  )!;
  expect(path.path).toEqual([at("B1"), at("C1")]);
  expect(path.editable).toBe(false);
  const other = expanded.matches.find((m) => m.owner.sheetId === "t")!;
  expect(other.editable).toBe(false);
  trace.jump(expanded, other);
  expect(p.getSnapshot().sheetId).toBe("t");
  const inputs = trace.read("precedents");
  expect(inputs.matches[0].token).toBe("Sales!A1");
  trace.jump(inputs, inputs.matches[0]);
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "s",
    selection: { row: 0, column: 0 },
  });
  p.select(at("B2"));
  const area = trace.read("precedents");
  trace.jump(area, area.matches[0]);
  expect(p.getSnapshot().range).toEqual({
    row: 0,
    column: 0,
    rows: 3,
    columns: 1,
  });
  expect(editor.getChangeRevision()).toBe(0);
  p.selectColumn(0);
  const column = trace.read("dependents");
  expect(column.label).toBe("Sales!A:A");
  expect(column.matches.every((m) => !m.editable)).toBe(true);
  expect(() => trace.read("precedents")).toThrow(/one cell/);
  trace.dispose();
  p.dispose();
});
it("binds a single page to selection and revision, paginates without repeating and invalidates on requery", () => {
  const { p, editor } = setup();
  const trace = createFormulaTrace(p, { limit: 1 });
  let page = trace.read("dependents");
  const ids = new Set<string>();
  expect(page.more).toBe(true);
  while (true) {
    expect(page.matches).toHaveLength(1);
    ids.add(page.matches[0].id);
    if (!page.more) break;
    const previous = page;
    page = trace.next(previous);
    expect(() => trace.next(previous)).toThrow(/expired/i);
  }
  expect(ids.size).toBe(7);
  p.select(at("B1"));
  const owner = trace.read("precedents");
  expect(Object.isFrozen(owner.matches)).toBe(true);
  expect(Object.isFrozen(owner.matches[0])).toBe(true);
  expect(owner.more).toBe(true);
  const last = trace.next(owner);
  expect(last.matches[0].start).toBe(5);
  expect(last.more).toBe(false);
  expect(() => trace.jump(last, { ...last.matches[0] })).toThrow();
  editor.apply(0, [{ ...at("C2"), value: "A3" }]);
  expect(() => trace.jump(last, last.matches[0])).toThrow();
  p.select(at("A1"));
  expect(
    createFormulaTrace(p, { limit: 1000 })
      .read("dependents")
      .matches.some((m) => m.kind === "runtime"),
  ).toBe(false);
  trace.dispose();
  trace.dispose();
  p.dispose();
});
it("does not grant authority to a copied, calculation-only, disposed or restricted view", () => {
  const { p, editor } = setup();
  const plain = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  expect(() => createFormulaTrace(plain)).toThrow();
  expect(() => createFormulaTrace({ ...p })).toThrow();
  expect(() => createFormulaTrace(p, { limit: 0 })).toThrow();
  expect(() => createFormulaTrace(p, { limit: 1001 })).toThrow();
  let version = 0;
  const readOnly = createFormulaTrace(p, {
    access: {
      version: () => version,
      allow: (a) => a.sheetId === "s" && a.left !== 3,
    },
  });
  const page = readOnly.read("dependents");
  expect(
    page.matches.every(
      (m) => m.owner.sheetId === "s" && m.owner.column !== 3 && !m.editable,
    ),
  ).toBe(true);
  expect(page.incomplete).toBe(true);
  version++;
  expect(() => readOnly.jump(page, page.matches[0])).toThrow(
    /changed|expired/i,
  );
  readOnly.dispose();
  expect(() => readOnly.read("dependents")).toThrow(/disposed/i);
  const other = createFormulaTrace(p);
  p.dispose();
  expect(() => other.read("dependents")).toThrow(/disposed/i);
  other.dispose();
  plain.dispose();
});
it("explains constant, non-formula and unresolved selections without claiming complete coverage", () => {
  const { p } = setup(),
    trace = createFormulaTrace(p);
  expect(trace.read("precedents").message).toMatch(/not a formula|no formula/i);
  p.select(at("D1"));
  expect(trace.read("precedents").message).toMatch(/no references/i);
  p.select(at("D3"));
  expect(trace.read("precedents").incomplete).toBe(true);
  p.draft("pending");
  expect(() => trace.read("dependents")).toThrow();
  expect(p.getSnapshot().draft).toBe("pending");
  trace.dispose();
  p.dispose();
});
it("distinguishes an unfinished downstream traversal from a complete cycle check", () => {
  const { p, entry, editor } = setup();
  entry.applyFormula(0, at("A1"), "B1");
  const trace = createFormulaTrace(p, { limit: 2 });
  let page = trace.read("dependents", true);
  expect(page.cycle).toBeUndefined();
  while (page.more) page = trace.next(page);
  expect(page.cycle).toBe(true);
  expect(editor.getChangeRevision()).toBe(1);
  p.undo();
  expect(() => trace.next(page)).toThrow();
  trace.dispose();
  p.dispose();
});
it("expires reads if a policy callback moves focus, and preserves a draft started during a jump", () => {
  const { p } = setup();
  let moving = true;
  const scoped = createFormulaTrace(p, {
    access: {
      version: () => 0,
      allow: () => {
        if (moving) {
          moving = false;
          p.select(at("D1"));
        }
        return true;
      },
    },
  });
  expect(() => scoped.read("dependents")).toThrow(/changed|expired/i);
  scoped.dispose();
  p.select(at("A1"));
  const trace = createFormulaTrace(p);
  const page = trace.read("dependents");
  let stop = () => {};
  stop = p.subscribe(() => {
    stop();
    p.draft("pending");
  });
  expect(() =>
    trace.jump(
      page,
      page.matches.find((m) => m.owner.sheetId === "t")!,
    ),
  ).toThrow();
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "t",
    mode: "edit",
    draft: "pending",
  });
  trace.dispose();
  p.dispose();
});
it("allows a live panel to follow a range jump without treating its read as navigation", () => {
  const { p } = setup(),
    trace = createFormulaTrace(p);
  p.select(at("B2"));
  const area = trace.read("precedents");
  let label = "";
  const stop = p.subscribe(() => {
    label = trace.read("dependents").label;
  });
  trace.jump(area, area.matches[0]);
  expect(label).toBe("Sales!A1:A3");
  stop();
  trace.dispose();
  p.dispose();
});
it("does not extend a column over a reentrant draft", () => {
  const { p, entry } = setup(),
    trace = createFormulaTrace(p);
  entry.applyFormula(0, at("D1"), "SUM(A:B)");
  p.select(at("D1"));
  const area = trace.read("precedents");
  let stop = () => {};
  stop = p.subscribe(() => {
    stop();
    p.select(at("A2"));
    p.draft("pending");
  });
  expect(() => trace.jump(area, area.matches[0])).toThrow();
  expect(p.getSnapshot()).toMatchObject({ mode: "edit", draft: "pending" });
  trace.dispose();
  p.dispose();
});
it("keeps a fresh result obtained by an earlier selection subscriber", () => {
  const { p } = setup();
  p.select(at("D1"));
  let page: ReturnType<typeof trace.read> | undefined;
  const stop = p.subscribe(() => {
    page = trace.read("dependents");
  });
  const trace = createFormulaTrace(p, { limit: 1 });
  p.select(at("A1"));
  expect(trace.next(page!).matches).toHaveLength(1);
  stop();
  trace.dispose();
  p.dispose();
});
it("never opens an unrelated sheet selection or expands a covered cell while tracing", () => {
  const { p, entry, editor } = setup();
  entry.applyFormula(0, at("C1"), "F1+'Other sheet'!B1");
  editor.applyLayout(1, [
    { kind: "merge", sheetId: "s", ...parseAddress("E1"), rows: 1, columns: 2 },
  ]);
  p.select(at("C1"));
  const trace = createFormulaTrace(p, {
    access: {
      allow: (a) => (a.sheetId === "s" ? a.left !== 4 : a.left === 1),
      version: () => 0,
    },
  });
  const page = trace.read("precedents");
  expect(page.matches).toHaveLength(2);
  const original = p.getSnapshot();
  let updates = 0;
  const stop = p.subscribe(() => updates++);
  for (const m of page.matches) expect(() => trace.jump(page, m)).toThrow();
  expect(updates).toBe(0);
  expect(p.getSnapshot()).toBe(original);
  stop();
  trace.dispose();
  p.dispose();
});
it("a newer read from a policy callback supersedes an in-flight precedent query", () => {
  const { p } = setup();
  p.select(at("B1"));
  let page: ReturnType<typeof trace.read> | undefined;
  let nested = false;
  const trace = createFormulaTrace(p, {
    access: {
      version: () => 0,
      allow: () => {
        if (!nested) {
          nested = true;
          page = trace.read("dependents");
        }
        return true;
      },
    },
  });
  expect(() => trace.read("precedents")).toThrow(/expired/i);
  trace.jump(page!, page!.matches[0]);
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 2 });
  trace.dispose();
  p.dispose();
});
it("marks references in unsupported formula source as read-only", () => {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...at("A1"), value: 1 },
          { ...at("B1"), value: { formula: "ABS(A1)" } },
        ],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry }),
    trace = createFormulaTrace(p);
  const page = trace.read("dependents");
  expect(page.matches[0]).toMatchObject({ token: "A1", editable: false });
  trace.dispose();
  p.dispose();
});
it("halts a range jump immediately when the policy callback disposes the trace", () => {
  const { p } = setup();
  p.select(at("B2"));
  const trace = createFormulaTrace(p, {
    access: {
      allow: () => true,
      version: () => {
        const { row, column } = p.getSnapshot().selection;
        if (!row && !column) trace.dispose();
        return 0;
      },
    },
  });
  const page = trace.read("precedents");
  expect(() => trace.jump(page, page.matches[0])).toThrow(/disposed/i);
  expect(p.getSnapshot().range.rows).toBe(1);
  p.dispose();
});
it("rewrites one chosen occurrence, preserves anchors and reports other static overlaps", () => {
  const { p, editor, stored } = setup(),
    trace = createFormulaTrace(p);
  const page = trace.read("dependents");
  const hit = page.matches.find((m) => m.token === "$A$1")!;
  const review = trace.preview!(page, [hit], "a2");
  expect(review.formulas).toEqual([
    { from: at("B1"), to: at("B1"), before: "$A$1+A1", after: "$A$2+A1" },
  ]);
  expect(review.excluded).toBe(5);
  expect(Object.isFrozen(review.formulas[0])).toBe(true);
  expect(stored("B1")).toEqual({ formula: "$A$1+A1" });
  expect(editor.canUndo()).toBe(false);
  expect(review.apply()).toBe(1);
  expect(() => review.apply()).toThrow(/expired/i);
  expect(stored("B1")).toEqual({ formula: "$A$2+A1" });
  expect(stored("B2")).toEqual({ formula: "SUM(A1:A3)" });
  expect(p.getSnapshot().calculated!(at("C1"))).toBe(6);
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  expect(
    trace.read("dependents").matches.filter((m) => m.editable),
  ).toHaveLength(1);
  p.undo();
  expect(stored("B1")).toEqual({ formula: "$A$1+A1" });
  p.redo();
  expect(stored("B1")).toEqual({ formula: "$A$2+A1" });
  trace.dispose();
  p.dispose();
});
it("offers no replacement to restricted reads and refuses ambiguous, indirect and forged occurrences", () => {
  const { p, editor } = setup(),
    trace = createFormulaTrace(p);
  const restricted = createFormulaTrace(p, {
    access: { allow: () => true, version: () => 0 },
  });
  expect(restricted.preview).toBeUndefined();
  const page = trace.read("dependents", true);
  const hit = page.matches.find((m) => m.editable)!;
  for (const m of page.matches.filter((m) => !m.editable)) {
    expect(() => trace.preview!(page, [m], "A2")).toThrow();
  }
  for (const ids of [
    [{ ...hit }],
    [],
    [hit, hit],
    new Array(10001).fill(hit),
  ]) {
    expect(() => trace.preview!(page, ids, "A2")).toThrow();
  }
  for (const at of [
    "A1",
    "A2:A3",
    "Other!A2",
    "A0",
    "XFE1",
    "D2",
    "$A$2",
    "=A2",
  ]) {
    expect(() => trace.preview!(page, [hit], at)).toThrow();
  }
  const other = restricted.read("dependents");
  expect(() => trace.preview!(other, [hit], "A2")).toThrow();
  const stale = trace.read("dependents");
  expect(() => trace.preview!(stale, [hit], "A2")).toThrow();
  expect(editor.getChangeRevision()).toBe(0);
  restricted.dispose();
  trace.dispose();
  p.dispose();
});
it("expires a preview on navigation, requery, pending draft or disposal", () => {
  for (const why of [
    "select",
    "read",
    "draft",
    "switch",
    "dispose",
    "revision",
    "cancel",
  ]) {
    const { p, editor, stored } = setup(),
      trace = createFormulaTrace(p);
    const page = trace.read("dependents");
    const review = trace.preview!(
      page,
      page.matches.filter((m) => m.editable),
      "A2",
    );
    expect(review.formulas[0].after).toBe("$A$2+A2");
    if (why === "select") p.select(at("A2"));
    if (why === "read") trace.read("dependents");
    if (why === "draft") p.draft("pending");
    if (why === "switch") p.activate("t");
    if (why === "dispose") trace.dispose();
    if (why === "revision") editor.apply(0, [{ ...at("A2"), value: 100 }]);
    if (why === "cancel") {
      review.cancel();
      review.cancel();
    }
    expect(() => review.apply()).toThrow(/expired|disposed/i);
    expect(stored("B1")).toEqual({ formula: "$A$1+A1" });
    if (why === "draft") expect(p.getSnapshot().draft).toBe("pending");
    trace.dispose();
    p.dispose();
  }
});
it("rechecks validators and protects newer previews owned by another view", () => {
  const { p, editor, entry, stored } = setup(),
    trace = createFormulaTrace(p);
  const second = createWorkbookPresenter(editor, { entry }),
    other = createFormulaTrace(second);
  function preview(t: typeof trace) {
    const page = t.read("dependents");
    return t.preview!(
      page,
      page.matches.filter((m) => m.editable),
      "A2",
    );
  }
  const old = preview(trace),
    fresh = preview(other);
  expect(() => old.apply()).toThrow(/superseded/i);
  old.cancel();
  expect(fresh.apply()).toBe(1);
  p.undo();
  const rejected = preview(trace);
  const stop = editor.registerValidator(() => [
    { code: "policy", field: "value", message: "blocked" },
  ]);
  expect(() => rejected.apply()).toThrow(/blocked/i);
  expect(stored("B1")).toEqual({ formula: "$A$1+A1" });
  stop();
  const clear = editor.registerValidator(() => {
    p.select(at("C2"));
    return [];
  });
  expect(() => preview(trace)).toThrow();
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  clear();
  trace.dispose();
  other.dispose();
  p.dispose();
  second.dispose();
});
it("checks teardown up to validation and keeps a committed revision when notifications close the view", () => {
  for (const phase of ["trace", "presenter", "notify"]) {
    const { p, editor, stored } = setup(),
      trace = createFormulaTrace(p);
    const page = trace.read("dependents");
    const plan = trace.preview!(
      page,
      page.matches.filter((m) => m.editable),
      "A2",
    );
    const stop =
      phase === "notify"
        ? editor.subscribe(() => {
            trace.dispose();
            p.dispose();
          })
        : editor.registerValidator(() => {
            if (phase === "trace") trace.dispose();
            else p.dispose();
            return [];
          });
    if (phase === "notify") {
      expect(plan.apply()).toBe(1);
      expect(stored("B1")).toEqual({ formula: "$A$2+A2" });
    } else {
      expect(() => plan.apply()).toThrow();
      expect(editor.getChangeRevision()).toBe(0);
    }
    stop();
    trace.dispose();
    p.dispose();
    editor.apply(editor.getChangeRevision(), [{ ...at("A2"), value: 20 }]);
  }
});
it("rejects non-ASCII address spellings and respects cancellation from validation", () => {
  const { p, editor } = setup(),
    trace = createFormulaTrace(p);
  const page = trace.read("dependents");
  const edits = page.matches.filter((m) => m.editable);
  for (const target of ["ß1", "ﬀ1", "ı1"])
    expect(() => trace.preview!(page, edits, target)).toThrow();
  const plan = trace.preview!(page, edits, "A3");
  const release = editor.registerValidator(() => {
    plan.cancel();
    return [];
  });
  expect(() => plan.apply()).toThrow();
  expect(editor.getChangeRevision()).toBe(0);
  expect(editor.canUndo()).toBe(false);
  release();
  trace.dispose();
  p.dispose();
});
it("closing another inspector during validation cannot cancel this preview", async () => {
  for (const method of ["cancel", "dispose"]) {
    const { p, entry, editor, stored } = setup(),
      second = createWorkbookPresenter(editor, { entry });
    const first = createFormulaTrace(p),
      other = createFormulaTrace(second);
    function propose(controller: typeof first) {
      const page = controller.read("dependents");
      return controller.preview!(
        page,
        page.matches.filter((m) => m.editable),
        "A3",
      );
    }
    const plan = propose(first);
    const release = editor.registerValidator(() => {
      if (method === "dispose") first.dispose();
      else plan.cancel();
      return [];
    });
    const result = propose(other);
    release();
    await Promise.resolve();
    expect(() => plan.apply()).toThrow();
    expect(result.apply()).toBe(1);
    expect(stored("B1")).toEqual({ formula: "$A$3+A3" });
    first.dispose();
    other.dispose();
    p.dispose();
    second.dispose();
  }
});
