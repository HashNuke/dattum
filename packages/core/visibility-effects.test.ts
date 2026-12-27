import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createCalculation,
  createFormulaTrace,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  copyWorksheetText,
  parseAddress,
  readStoredCell,
  reviewConditionalFormatting,
} from "./src/index.js";

const at = (address: string, sheetId = "sales") => ({
  ...parseAddress(address),
  sheetId,
});
function setup() {
  const { editor, entry, visibility } = createAuthoredWorkbook({
    source: "new",
    visibility: true,
    formulas: true,
    workbook: createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: [
          { ...at("A1"), value: 2 },
          { ...at("A2"), value: 5 },
          { ...at("B1"), value: "A1" },
          { ...at("C1"), value: { formula: "INDIRECT(B1)" } },
          { ...at("D1"), value: { formula: "SUM(A1:A2)" } },
        ],
      },
      {
        id: "report",
        name: "Report",
        cells: [{ ...at("A1"), value: { formula: "Sales!C1+Sales!D1" } }],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  return { editor, p, visibility };
}

it("retains range and observed dependencies and updates visible results through hidden sources", () => {
  const { editor, p, visibility: v } = setup();
  const calc = createCalculation(editor);
  const d = calc.dependencies();
  const q = { sheetId: "sales", area: "A1", limit: 1, revision: 0 };
  const report = () => calc.read(at("A1", "report"));
  const observed = (area: string) =>
    d
      .dependents({
        ...q,
        area,
        limit: 10,
        revision: editor.getChangeRevision(),
      })
      .matches.filter((m) => m.kind === "runtime");
  const trace = createFormulaTrace(p);
  try {
    expect(report()).toBe(9);
    expect(observed("A1")).toHaveLength(1);
    const { cursor } = d.dependents(q);
    expect(cursor).toBeDefined();
    const old = trace.read("dependents");
    v.hide(0, "sales");
    expect(() => d.dependents({ ...q, cursor, revision: 1 })).toThrow();
    expect(() => trace.jump(old, old.matches[0])).toThrow();
    expect(trace.read("precedents")).toMatchObject({
      matches: [],
      hiddenMatches: 2,
    });
    expect(report()).toBe(9);
    expect(copyWorksheetText(p).text).toBe("9");
    editor.apply(1, [{ ...at("A1"), value: 8 }]);
    expect(report()).toBe(21);
    expect(copyWorksheetText(p).text).toBe("21");
    editor.apply(2, [{ ...at("B1"), value: "A2" }]);
    expect(observed("A1")).toHaveLength(0);
    expect(observed("A2")).toHaveLength(1);
    expect(report()).toBe(18);
    editor.apply(3, [{ ...at("A2"), value: 4 }]);
    expect(report()).toBe(16);
    v.show(4, "sales");
    expect(report()).toBe(16);
    const visible = trace.read("precedents");
    expect(visible.hiddenMatches).toBeUndefined();
    expect(visible.matches.map((m) => m.label)).toEqual([
      "Sales!C1",
      "Sales!D1",
    ]);
    editor.undo();
    editor.undo();
    expect(report()).toBe(18);
    expect(trace.read("precedents").hiddenMatches).toBe(2);
  } finally {
    trace.dispose();
    calc.dispose();
    p.dispose();
  }
});

it("expires cell and structural approvals even if undo restores the old geometry", () => {
  const { editor, p, visibility: v } = setup();
  try {
    const proposal = editor.preview({
      version: 1,
      transactionId: "before-hide",
      baseRevision: 0,
      operations: [{ kind: "setCell", ...at("A1"), expected: 2, value: 10 }],
    });
    if (!proposal.ok) throw Error(proposal.error.code);
    const plan = editor.previewReferences({
      kind: "insert",
      axis: "row",
      sheetId: "sales",
      before: 1,
      revision: 0,
    });
    v.hide(0, "report");
    expect(editor.getStructureRevision()).toBe(0);
    editor.undo();
    expect(() => editor.commit(proposal.previewId)).toThrow(/stale/i);
    expect(() => editor.commitReferences(plan.token)).toThrow();
    expect(readStoredCell(editor.getWorkbook().sheets[0], at("A1"))).toBe(2);
    expect(editor.history()).toMatchObject({ undo: 0, redo: 1 });
  } finally {
    p.dispose();
  }
});

it("withdraws hidden rules, retains their priority and expires old controls", () => {
  const { editor, p, visibility: v } = setup();
  try {
    editor.setConditions(
      0,
      ["sales", "report"].map((sheetId) => ({
        ...at("A1", sheetId),
        rows: 1,
        columns: 1,
        expression: "A1>1",
        appearance: { fill: "#ABCDEF" },
      })),
    );
    const old = reviewConditionalFormatting(p);
    const original = editor.getWorkbook().conditions;
    v.hide(1, "sales");
    expect(() => old.remove(old.rules[0])).toThrow();
    expect(() => old.goTo(old.rules[0])).toThrow(/worksheet changed/i);
    const hidden = reviewConditionalFormatting(p);
    expect(hidden.hiddenRules).toBe(1);
    expect(hidden.rules.map((r) => [r.index, r.sheetName])).toEqual([
      [1, "Report"],
    ]);
    v.show(2, "sales");
    expect(reviewConditionalFormatting(p).rules.map((r) => r.index)).toEqual([
      0, 1,
    ]);
    expect(editor.getWorkbook().conditions).toBe(original);
  } finally {
    p.dispose();
  }
});

it.each(["hide", "undo", "show and return"] as const)(
  "discards a delayed clipboard read across %s",
  async (mode) => {
    const { editor, p, visibility: v } = setup();
    const m = createWorksheetMenus(p, { read: async () => "35" });
    try {
      if (mode === "undo") v.hide(0, "sales");
      const pending = m.run("paste", "context");
      if (mode === "undo") editor.undo();
      else {
        v.hide(0, "sales");
        if (mode === "show and return") {
          v.show(1, "sales");
          p.activate("sales");
        }
      }
      await expect(pending).rejects.toThrow(/target changed/i);
      expect(p.getSnapshot()).toMatchObject({
        mode: "navigate",
        sheetId: mode === "show and return" ? "sales" : "report",
      });
      expect(readStoredCell(editor.getWorkbook().sheets[0], at("A1"))).toBe(2);
    } finally {
      m.dispose();
      p.dispose();
    }
  },
);
