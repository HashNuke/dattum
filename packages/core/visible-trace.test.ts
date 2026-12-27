import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createFormulaTrace,
  createWorkbook,
  createWorkbookPresenter,
  parseAddress,
  type FormulaTraceOptions,
} from "./src/index.js";
const f = (pos: string, formula: string) => ({
  ...parseAddress(pos),
  value: { formula },
});
function setup(options?: FormulaTraceOptions) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "o",
        name: "Orders",
        cells: [
          { ...parseAddress("A1"), value: 2 },
          f("B1", "A1*2"),
          f("D1", "C1+1"),
        ],
      },
      {
        id: "r",
        name: "Rates",
        visibility: "hidden",
        cells: [f("A1", "SUM(Orders!A1:A2)")],
      },
      {
        id: "i",
        name: "Internal",
        visibility: "veryHidden",
        cells: [f("A1", "Rates!A1*3")],
      },
      {
        id: "c",
        name: "Catalog",
        cells: [f("A1", "Internal!A1+1"), f("B1", "Rates!A1+C1+Rates!A1")],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  return { p, editor, trace: createFormulaTrace(p, options) };
}
it("keeps visible dependents through both hidden states and withholds unsafe replacements", () => {
  const { p, editor, trace } = setup();
  const page = trace.read("dependents", true);
  expect(page.matches.map((m) => m.label).sort()).toEqual([
    "Catalog!A1",
    "Catalog!B1",
    "Orders!B1",
  ]);
  expect(page.hiddenMatches).toBe(2);
  expect(page.more).toBe(false);
  expect(page.incomplete).toBe(false);
  expect(page.matches.every((m) => !m.editable)).toBe(true);
  const direct = page.matches.find((m) => m.label === "Orders!B1")!;
  expect(() => trace.preview!(page, [direct], "E1")).toThrow();
  expect(editor.getChangeRevision()).toBe(0);
  const far = page.matches.find((m) => m.label === "Catalog!A1")!;
  expect(far.via).toEqual(["Hidden worksheet", "Hidden worksheet"]);
  expect(page.matches.flatMap((m) => m.via).join()).not.toMatch(
    /Rates|Internal/,
  );
  trace.jump(page, far);
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "c",
    selection: parseAddress("A1"),
  });
  const inputs = trace.read("precedents");
  expect(inputs.matches).toEqual([]);
  expect(inputs.hiddenMatches).toBe(1);
  expect(inputs.message).toBeUndefined();
  expect(() => trace.jump(inputs, far)).toThrow();
  expect(p.getSnapshot().sheetId).toBe("c");
});
it("counts skipped matches cumulatively without consuming an unbounded page", () => {
  const { trace, p } = setup({ limit: 1 });
  let page = trace.read("dependents", true);
  expect(page.matches[0]).toMatchObject({
    label: "Orders!B1",
    editable: false,
  });
  expect(page.more).toBe(true);
  expect(() => trace.preview!(page, page.matches, "B2")).toThrow();
  const visible: string[] = [];
  while (page.more) {
    const before = page;
    page = trace.next(page);
    expect(() => trace.next(before)).toThrow(/expired/i);
    expect(page.matches.length).toBeLessThanOrEqual(1);
    if (!page.matches.length) {
      expect(page.message).toBeUndefined();
      expect(page.hiddenMatches).toBeGreaterThan(0);
    }
    visible.push(...page.matches.map((m) => m.label));
  }
  expect(visible.sort()).toEqual(["Catalog!A1", "Catalog!B1"]);
  expect(page.hiddenMatches).toBe(2);
  p.activate("c");
  p.select(parseAddress("B1"));
  const first = trace.read("precedents");
  expect(first).toMatchObject({ matches: [], hiddenMatches: 1, more: true });
  const second = trace.next(first);
  expect(second.matches.map((m) => m.label)).toEqual(["Catalog!C1"]);
  expect(second.hiddenMatches).toBe(1);
  expect(trace.next(second)).toMatchObject({
    matches: [],
    hiddenMatches: 2,
    more: false,
  });
});
it("keeps unrelated local replacements editable when no hidden edge is involved", () => {
  const { trace, p } = setup();
  p.select(parseAddress("C1"));
  const page = trace.read("dependents");
  expect(page.matches[0].editable).toBe(true);
  expect(trace.preview!(page, page.matches, "E1").apply()).toBe(1);
});
it("does not count hidden references outside the host policy", () => {
  const { trace } = setup({
    access: { version: () => 0, allow: (a) => a.sheetId === "o" },
  });
  const page = trace.read("dependents", true);
  expect(page.matches.map((m) => m.label)).toEqual(["Orders!B1"]);
  expect(page.hiddenMatches).toBeUndefined();
  expect(page.incomplete).toBe(true);
});
it("updates observed hidden targets after editing the address and undoing", () => {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "o",
        name: "Orders",
        cells: [
          { ...parseAddress("A1"), value: 3 },
          { ...parseAddress("A2"), value: "Rates!A1" },
          f("B1", "INDIRECT(A2)"),
        ],
      },
      {
        id: "r",
        name: "Rates",
        visibility: "hidden",
        cells: [{ ...parseAddress("A1"), value: 5 }],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  p.select(parseAddress("B1"));
  const trace = createFormulaTrace(p);
  const hidden = trace.read("precedents");
  expect(hidden.hiddenMatches).toBe(1);
  expect(hidden.matches.map((m) => m.label)).toEqual(["Orders!A2"]);
  editor.apply(0, [{ sheetId: "o", ...parseAddress("A2"), value: "A1" }]);
  expect(() => trace.jump(hidden, hidden.matches[0])).toThrow(/expired/i);
  const visible = trace.read("precedents");
  expect(visible.hiddenMatches).toBeUndefined();
  expect(visible.matches.find((m) => m.kind === "runtime")?.label).toBe(
    "Orders!A1",
  );
  editor.undo();
  expect(trace.read("precedents").hiddenMatches).toBe(1);
});
it("withholds replacement when unresolved references can hide further effects", () => {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      { id: "o", name: "Orders", cells: [f("B1", "A1+1")] },
      {
        id: "r",
        name: "Rates",
        visibility: "veryHidden",
        cells: [f("C1", 'INDIRECT("missing")')],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const trace = createFormulaTrace(p);
  const page = trace.read("dependents");
  expect(page.incomplete).toBe(true);
  expect(page.matches[0].editable).toBe(false);
  expect(() => trace.preview!(page, page.matches, "B2")).toThrow();
});
it.each([false, true])(
  "revisits early pages only after proving the whole query safe (hidden match %s)",
  (hidden) => {
    const { editor, entry } = createAuthoredWorkbook({
      source: "new",
      formulas: true,
      workbook: createWorkbook([
        {
          id: "o",
          name: "Orders",
          cells: [f("B1", "A1*2"), f("B2", "A1*3"), f("B3", "SUM(A1:A2)")],
        },
        {
          id: "r",
          name: "Rates",
          visibility: "hidden",
          cells: hidden ? [f("C1", "Orders!A1")] : [],
        },
      ]),
    });
    const p = createWorkbookPresenter(editor, { entry });
    const trace = createFormulaTrace(p, { limit: 1 });
    let page = trace.read("dependents");
    expect(page.matches[0].editable).toBe(false);
    page = trace.first(trace.next(page));
    expect(page.matches[0].editable).toBe(false);
    while (page.more) page = trace.next(page);
    const first = trace.first(page);
    expect(() => trace.first(page)).toThrow(/expired/i);
    expect(first.matches[0]).toMatchObject({
      label: "Orders!B1",
      editable: !hidden,
    });
    const second = trace.next(first);
    expect(second.matches[0]).toMatchObject({
      label: "Orders!B2",
      editable: !hidden,
    });
    if (hidden)
      expect(() => trace.preview!(second, second.matches, "D1")).toThrow();
    else expect(trace.preview!(second, second.matches, "D1").apply()).toBe(1);
    p.select(parseAddress("A2"));
    expect(() => trace.first(second)).toThrow(/expired/i);
  },
);
