import { it, expect, vi } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createCalculation,
  parseAddress,
  address,
  type DependencyQuery,
} from "./src/index.js";
const at = (s: string) => ({ ...parseAddress(s), sheetId: "s" });
const f = (s: string, formula: string) => ({ ...at(s), value: { formula } });
function setup() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...at("B5"), value: 3 },
          { ...at("C5"), value: 5 },
          f("D2", "$B$5+B5"),
          f("D3", "SUM(B2:B10)"),
          f("D4", "SUM(B:B)"),
          f("E1", "D2+3"),
          f("F1", "IF(FALSE,F1,1)"),
        ],
      },
      { id: "o", name: "Other", cells: [f("A1", "B5"), f("A2", "Sales!E1")] },
    ]),
  });
  const calc = createCalculation(editor);
  return { editor, calc };
}
const q: DependencyQuery = { sheetId: "s", area: "B5", revision: 0, limit: 10 };
it("keeps repeated occurrences and compact spans distinct from downstream owners", () => {
  const { calc } = setup();
  const d = calc.dependencies();
  const page = d.dependents(q);
  expect(page.matches.map((m) => address(m.owner)).sort()).toEqual([
    "D2",
    "D2",
    "D3",
    "D4",
  ]);
  expect(new Set(page.matches.map((m) => m.id)).size).toBe(4);
  expect(
    d.dependents({ ...q, match: "exact" }).matches.map((m) => m.token),
  ).toEqual(["$B$5", "B5"]);
  expect(
    d.dependents({ ...q, area: "B:B", match: "contained" }).matches,
  ).toHaveLength(4);
  expect(
    d.dependents({ ...q, area: "B2:B10", match: "contained" }).matches,
  ).toHaveLength(3);
  expect(d.precedents(at("D2"), 0).matches).toHaveLength(2);
  const all = d.dependents({ ...q, downstream: true });
  expect(
    all.matches
      .filter((m) => m.path.length > 1)
      .map((m) => m.path.map(address)),
  ).toEqual([
    ["D2", "E1"],
    ["D2", "E1", "A2"],
  ]);
  expect(d.dependents({ ...q, area: "F1", downstream: true }).cycle).toBe(true);
  calc.dispose();
});
it("binds paging and watchers to revisions and filters owners and paths", () => {
  const { calc, editor } = setup();
  let scope = 1;
  const restricted = calc.dependencies({
    version: () => scope,
    allow: (a) => a.sheetId === "s" && a.left !== 3,
  });
  expect(restricted.dependents({ ...q, downstream: true }).matches).toEqual([]);
  const d = calc.dependencies({ version: () => scope, allow: () => true });
  const first = d.dependents({ ...q, limit: 2 });
  expect(first.truncated).toBe(true);
  const second = d.dependents({ ...q, limit: 2, cursor: first.cursor });
  expect(
    new Set([...first.matches, ...second.matches].map((m) => m.id)).size,
  ).toBe(4);
  scope++;
  expect(() =>
    d.dependents({ ...q, limit: 2, cursor: first.cursor }),
  ).toThrow();
  const listener = vi.fn();
  const stop = d.watchDependents(
    { sheetId: "s", area: "B5", limit: 10 },
    listener,
  );
  editor.applyFormulas(0, [{ ...at("D2"), formula: "C5" }]);
  expect(listener.mock.lastCall?.[0].removed).toHaveLength(2);
  expect(() => d.dependents(q)).toThrow();
  stop();
  editor.undo();
  expect(listener).toHaveBeenCalledOnce();
  calc.dispose();
});
it("replaces observed INDIRECT edges, marks unresolved reads and retires old triggers", () => {
  const { editor, calc } = setup();
  editor.apply(0, [{ ...at("A1"), value: "B5" }]);
  editor.applyFormulas(1, [{ ...at("A2"), formula: "INDIRECT(A1)" }]);
  const d = calc.dependencies();
  const runtime = (area: string) =>
    d
      .dependents({ ...q, area, revision: editor.getChangeRevision() })
      .matches.filter((m) => m.kind === "runtime");
  expect(runtime("B5")).toHaveLength(1);
  expect(calc.read(at("A2"))).toBe(3);
  editor.apply(2, [{ ...at("A1"), value: "C5" }]);
  expect(runtime("B5")).toHaveLength(0);
  expect(runtime("C5")).toHaveLength(1);
  editor.apply(3, [{ ...at("B5"), value: 6 }]);
  expect(calc.stats().evaluated).toBe(5);
  editor.apply(4, [{ ...at("A1"), value: "missing" }]);
  expect(runtime("C5")).toHaveLength(0);
  expect(d.dependents({ ...q, revision: 5 }).incomplete).toBe(true);
  expect(calc.read(at("A2"))).toEqual({ error: "#REF!" });
  calc.dispose();
});
it("matches an independent scan over rectangles after edits and undo", () => {
  const cells = Array.from({ length: 300 }, (_, i) => {
    const top = (i * 71) % 50,
      left = (i * 11) % 6,
      bottom = top + (i % 13),
      right = left + (i % 3);
    return {
      row: i,
      column: 10,
      value: {
        formula:
          "SUM(" +
          address({ row: top, column: left }) +
          ":" +
          address({ row: bottom, column: right }) +
          ")",
      },
      top,
      left,
      bottom,
      right,
    };
  });
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Sales", cells }]),
  });
  const calc = createCalculation(editor),
    inspector = calc.dependencies();
  for (let i = 0; i < 60; i++) {
    if (i === 20) editor.applyFormulas(0, [{ ...at("K1"), formula: "5" }]);
    if (i === 40) editor.undo();
    const top = i % 50,
      left = (i * 13) % 7,
      bottom = top + 4,
      right = left + 1;
    const expected = cells
      .filter(
        (c) =>
          !(c.row === 0 && i >= 20 && i < 40) &&
          c.top <= bottom &&
          c.bottom >= top &&
          c.left <= right &&
          c.right >= left,
      )
      .map((c) => c.row);
    const revision = editor.getChangeRevision();
    const found = inspector.dependents({
      ...q,
      revision,
      area:
        address({ row: top, column: left }) +
        ":" +
        address({ row: bottom, column: right }),
      limit: 1000,
    });
    expect(found.matches.map((m) => m.owner.row).sort((a, b) => a - b)).toEqual(
      expected,
    );
  }
  calc.dispose();
});
it("distinguishes unresolved dynamic expressions from quoted INDIRECT text", () => {
  const { editor, calc } = setup();
  editor.applyFormulas(0, [
    { ...at("A1"), formula: 'INDIRECT("B5")+INDIRECT("missing")' },
    { ...at("A2"), formula: '"INDIRECT("' },
  ]);
  const d = calc.dependencies();
  expect(d.precedents(at("A1"), 1).incomplete).toBe(true);
  expect(d.precedents(at("A2"), 1).incomplete).toBe(false);
  expect(d.dependents({ ...q, revision: 1 }).incomplete).toBe(true);
  calc.dispose();
});
it("cleans watchers on calculation disposal", () => {
  const { editor, calc } = setup(),
    log = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    calc
      .dependencies()
      .watchDependents({ sheetId: "s", area: "B5", limit: 10 }, () => {
        throw Error();
      });
    calc.dispose();
    editor.apply(0, [{ ...at("B5"), value: 9 }]);
    expect(log).not.toHaveBeenCalled();
  } finally {
    log.mockRestore();
  }
});
it("checks exactly the captured coordinate for authorized precedent reads", () => {
  const { calc } = setup();
  let calls = 0;
  const d = calc.dependencies({ version: () => 1, allow: (a) => a.left !== 3 });
  const target = {
    sheetId: "s",
    row: 1,
    get column() {
      return calls++ < 2 ? 0 : 3;
    },
  };
  expect(d.precedents(target, 0).matches).toHaveLength(0);
  expect(calls).toBe(1);
  calc.dispose();
});
it("detects cycles between siblings in a downstream traversal", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Sales", cells: [f("B1", "A1+C1"), f("C1", "A1+B1")] },
    ]),
  });
  const calc = createCalculation(editor);
  expect(
    calc.dependencies().dependents({ ...q, area: "A1", downstream: true })
      .cycle,
  ).toBe(true);
  calc.dispose();
});
it("coalesces nested updates and honors disposal during notification", () => {
  const { editor, calc } = setup(),
    seen: number[] = [];
  let stop = () => {};
  editor.subscribe(() => {
    if (editor.getChangeRevision() === 1)
      editor.apply(1, [{ ...at("C5"), value: 9 }]);
    else if (editor.getChangeRevision() === 3) stop();
  });
  stop = calc
    .dependencies()
    .watchDependents({ sheetId: "s", area: "B5", limit: 10 }, (u) =>
      seen.push(u.page.revision),
    );
  editor.apply(0, [{ ...at("B5"), value: 9 }]);
  editor.apply(2, [{ ...at("B5"), value: 10 }]);
  expect(seen).toEqual([2]);
  calc.dispose();
});
it("denies malformed host policies instead of falling back to unrestricted access", () => {
  const { calc } = setup();
  for (const invalid of [null, false, 0, {}, { allow: () => true }])
    expect(() => calc.dependencies(invalid as never)).toThrow();
  calc.dispose();
});
