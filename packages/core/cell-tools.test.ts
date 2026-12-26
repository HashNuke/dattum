import { expect, it, vi } from "vitest";
import {
  cellTools,
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  parseAddress,
  readStoredCell,
  type StoredValue,
  type WorkbookPresenter,
} from "./src/index.js";

const at = (a: string, sheetId = "s") => ({ ...parseAddress(a), sheetId });
const cell = (a: string, value: StoredValue) => ({ ...parseAddress(a), value });
function commands(p: WorkbookPresenter) {
  const { group, commands } = cellTools();
  return createWorksheetMenus(
    p,
    {},
    { bar: [group], context: group.items, commands },
  );
}
function setup(values: Record<string, StoredValue>, formulas = true) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Object.entries(values).map(([a, v]) => cell(a, v)),
      },
      {
        id: "r",
        name: "Report",
        cells: [cell("A1", { formula: "Sales!B1+1" })],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const menu = commands(p);
  const select = (a: string, b?: string) => {
    p.select(at(a));
    if (b) p.extend(at(b));
  };
  return {
    p,
    editor,
    select,
    menu,
    read: (a: string) => readStoredCell(editor.getWorkbook().sheets[0], at(a)),
    result: (a: string, sheetId?: string) =>
      p.getSnapshot().calculated!(at(a, sheetId)),
    clear: () => menu.run("clearContents", "bar"),
  };
}

it("clears mixed source and scalar values in one batch and repairs all dependencies on undo", async () => {
  const { p, editor, select, clear, result, read } = setup({
    A1: 2,
    B1: { formula: "A1*3" },
    D1: false,
    E1: "",
    F1: "text",
    A2: { formula: "SUM(A1:B1)" },
    B2: { formula: "10/A1" },
  });
  select("F1", "A1");
  const notify = vi.fn();
  editor.subscribeChanges(notify);
  expect(result("A1", "r")).toBe(7);
  expect(result("A2")).toBe(8);
  await clear();
  expect(notify).toHaveBeenCalledTimes(1);
  expect(notify.mock.calls[0][0]).toMatchObject({
    origin: "formula-entry",
    changes: { length: 5 },
  });
  expect(editor.history()).toEqual({ undo: 1, redo: 0, cells: 5 });
  expect(["A1", "B1", "D1", "E1", "F1"].map(read)).toEqual(
    Array(5).fill(undefined),
  );
  expect(result("A1", "r")).toBe(1);
  expect(result("B2")).toEqual({ error: "#DIV/0!" });
  expect(result("A2")).toBe(0);
  p.undo();
  expect(read("B1")).toEqual({ formula: "A1*3" });
  expect(read("E1")).toBe("");
  expect(result("A1", "r")).toBe(7);
  expect(result("A2")).toBe(8);
  expect(result("B2")).toBe(5);
  p.redo();
  expect(result("A2")).toBe(0);
});
it("can break a cycle and restore it", async () => {
  const { p, clear, result } = setup({
    A1: { formula: "B1+1" },
    B1: { formula: "A1+1" },
  });
  expect(result("B1")).toEqual({ error: "#CYCLE!" });
  await clear();
  expect(result("B1")).toBe(1);
  p.undo();
  expect(result("B1")).toEqual({ error: "#CYCLE!" });
});
it("preserves percent entry, undo and redo when a clear is empty", async () => {
  const { p, editor, select, read, clear } = setup({ A1: 0.125 }, false);
  editor.applyFormats(0, [{ ...at("A1"), rows: 1, columns: 1, code: "0.0%" }]);
  await clear();
  p.draft("5");
  p.commit();
  expect(read("A1")).toBe(0.05);
  p.undo();
  const before = editor.history();
  const book = editor.getWorkbook();
  select("A2", "XFD1048576");
  await clear();
  expect(editor.getWorkbook()).toBe(book);
  expect(editor.history()).toEqual(before);
  p.redo();
  expect(read("A1")).toBe(0.05);
});
it.each([
  [{ formula: "1+2", cached: 3 }, true],
  [{ error: "#N/A" }, true],
  [{ formula: "1+2" }, false],
] as const)(
  "never partially clears a protected last cell %o",
  async (last, formulas) => {
    const { editor, p, clear } = setup({ A1: 2, A1048576: last }, formulas);
    const before = editor.getWorkbook();
    p.selectColumn(0);
    await expect(clear()).rejects.toThrow(/read.only|protected/i);
    expect(editor.getWorkbook()).toBe(before);
    expect(editor.canUndo()).toBe(false);
  },
);
it("clears sparse whole rows and columns and updates sheet bounds", async () => {
  const { editor, p, clear, read } = setup({
    A1: 2,
    XFD1: 4,
    XFD1048576: "end",
  });
  p.selectRow(0);
  await clear();
  expect(read("XFD1")).toBeUndefined();
  expect(read("XFD1048576")).toBe("end");
  p.selectColumn(16383);
  await clear();
  expect(editor.getWorkbook().sheets[0]).toMatchObject({ rows: 0, columns: 0 });
  p.undo();
  p.undo();
  expect(read("XFD1")).toBe(4);
});
it("keeps ordinary presenters, copied handles, drafts and stale snapshots out", async () => {
  const { p, editor, clear, select } = setup({ A1: 2 });
  const plain = createWorkbookPresenter(editor);
  expect(
    commands(plain)
      .items("bar")
      .every((i) => i.disabled),
  ).toBe(true);
  const command = cellTools().commands.find((c) => c.id === "clearContents")!;
  const ctx = { snapshot: p.getSnapshot(), origin: "bar" as const };
  expect(() => command.run({ ...ctx, presenter: { ...p } })).toThrow();
  select("B1");
  expect(() => command.run({ ...ctx, presenter: p })).toThrow(/changed/i);
  p.draft("abc");
  await expect(clear()).rejects.toThrow(/unavailable/i);
  expect(p.getSnapshot()).toMatchObject({ mode: "edit", draft: "abc" });
  expect(editor.canUndo()).toBe(false);
});
it.each([true, false])(
  "retains the exact target when validation rejects a clear or tries to close the presenter (formulas %s)",
  async (formulas) => {
    const { p, editor, clear, select, read } = setup({ A1: 2 }, formulas);
    const remove = editor.registerValidator(() => {
      expect(() => select("C1")).toThrow(/in progress/);
      return [{ code: "policy", field: "value", message: "blocked" }];
    });
    await expect(clear()).rejects.toThrow("blocked");
    expect(p.getSnapshot().selection).toEqual(parseAddress("A1"));
    remove();
    const release = editor.registerValidator(() => {
      p.dispose();
      return [];
    });
    await expect(clear()).rejects.toThrow(/during validation/);
    expect(read("A1")).toBe(2);
    expect(editor.canUndo()).toBe(false);
    release();
    await clear();
    expect(read("A1")).toBeUndefined();
  },
);
it("protects the entire area of tables and partial merges before testing whether it is empty", async () => {
  const { editor, select, clear, read } = setup({
    A1: "Food",
    B1: "Units",
    A2: "Jam",
    B2: 3,
    C3: "Note",
    D1: 4,
  });
  editor.defineTable(0, { name: "Foods", ...at("A1"), rows: 2, columns: 2 });
  editor.applyLayout(1, [{ kind: "merge", ...at("C3"), rows: 2, columns: 2 }]);
  select("A1", "D2");
  await expect(clear()).rejects.toThrow(/table/i);
  select("D2", "E3");
  await expect(clear()).rejects.toThrow(/merged/i);
  expect(editor.getChangeRevision()).toBe(2);
  select("D4");
  await clear();
  expect(read("C3")).toBeUndefined();
  expect(editor.getWorkbook().layout).toHaveLength(1);
  expect(read("D1")).toBe(4);
});
it("keeps the public formula writer separate from the mixed clear grant", () => {
  const { editor } = setup({ A1: 1, B1: { formula: "1" } });
  expect(() =>
    editor.applyFormulas(0, [
      { ...at("B1"), formula: undefined },
      { ...at("A1"), formula: undefined },
    ]),
  ).toThrow("Expected a formula");
  expect(editor.getChangeRevision()).toBe(0);
});
it("refuses a header plus 100,000 values without writing or dropping earlier history", async () => {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Array.from({ length: 100001 }, (_, row) => ({
          row,
          column: 0,
          value: row || "Units",
        })),
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const menu = commands(p);
  editor.applyLayout(0, [
    { kind: "width", sheetId: "s", column: 1, pixels: 123 },
  ]);
  p.selectColumn(0);
  await expect(menu.run("clearContents", "context")).rejects.toThrow(/100,000/);
  expect(editor.history()).toMatchObject({ undo: 1, redo: 0 });
  expect(editor.getChangeRevision()).toBe(1);
  p.dispose();
});
it.each([
  ["A1", "C1"],
  ["C1", "A1"],
  ["A1", "B1"],
])(
  "includes the full merged endpoint %s to %s without clearing its neighbour",
  async (a, b) => {
    const { editor, select, read, clear } = setup({ A1: 1, B1: 2, D1: 3 });
    editor.applyLayout(0, [
      { kind: "merge", ...at("B1"), rows: 1, columns: 2 },
    ]);
    select(a, b);
    await clear();
    expect([read("A1"), read("B1"), read("D1")]).toEqual([
      undefined,
      undefined,
      3,
    ]);
  },
);
it("protects the owner of a partially intersected interior merge", async () => {
  const { editor, select, read, clear } = setup({ A1: 1, B1: 2, C1: 3 });
  editor.applyLayout(0, [{ kind: "merge", ...at("B1"), rows: 2, columns: 1 }]);
  select("A1", "C1");
  await expect(clear()).rejects.toThrow(/merged/);
  expect(read("B1")).toBe(2);
});
it("uses the displayed rectangle when an endpoint widens a vertical selection", async () => {
  const { p, editor, select, read, clear } = setup({
    B1: 2,
    B2: 3,
    C2: 4,
    D2: 5,
  });
  editor.applyLayout(0, [{ kind: "merge", ...at("B1"), rows: 1, columns: 2 }]);
  select("C2", "C1");
  expect(p.project(4, 4).label).toBe("B1:C2");
  await clear();
  expect([read("B1"), read("B2"), read("C2"), read("D2")]).toEqual([
    undefined,
    undefined,
    undefined,
    5,
  ]);
  p.undo();
  expect(read("B2")).toBe(3);
});
