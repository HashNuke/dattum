import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  insertionTools,
  parseAddress,
  readStoredCell,
  type ReferencePolicy,
  type StoredValue,
} from "./src/index.js";

const at = (a: string) => ({ ...parseAddress(a), sheetId: "s" });
function setup(
  values: Record<string, StoredValue> = {},
  formulas = true,
  policy?: ReferencePolicy,
) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Object.entries(values).map(([a, value]) => ({
          ...at(a),
          value,
        })),
      },
      { id: "r", name: "Report" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const tools = insertionTools({ policy });
  const menu = createWorksheetMenus(
    p,
    {},
    {
      bar: [tools.group],
      context: tools.group.items,
      commands: tools.commands,
    },
  );
  const select = (a: string, b?: string) => {
    p.select(at(a));
    if (b) p.extend(at(b));
  };
  return {
    editor,
    p,
    menu,
    select,
    read: (a: string) => readStoredCell(editor.getWorkbook().sheets[0], at(a)),
    run: (id: string) => menu.run(id, "bar"),
    label: () => p.project(4, 4).label,
  };
}

it("inserts around reversed rectangles and leaves the new region ready for input", async () => {
  const { editor, p, select, run, label, read } = setup({
    A1: 1,
    B2: 3,
    C3: 5,
    D4: 7,
    F1: { formula: "SUM(A1:D4)" },
  });
  select("C3", "B2");
  await run("insertRowsBelow");
  expect(label()).toBe("B4:C5");
  expect(read("D6")).toBe(7);
  expect(read("F1")).toEqual({ formula: "SUM(A1:D6)" });
  await run("insertColumnsRight");
  expect(label()).toBe("D4:E5");
  expect(read("F6")).toBe(7);
  expect(read("H1")).toEqual({ formula: "SUM(A1:F6)" });
  p.draft("9");
  p.commit();
  expect(read("D4")).toBe(9);
  expect(p.getSnapshot().calculated!(at("H1"))).toBe(25);
  expect(editor.history().undo).toBe(3);
  p.undo();
  p.undo();
  p.undo();
  expect(read("F1")).toEqual({ formula: "SUM(A1:D4)" });
  expect(p.getSnapshot().calculated!(at("F1"))).toBe(16);
});
it("keeps a whole band and refuses a perpendicular insert", async () => {
  const { p, label, run, read, menu } = setup({ A2: 1, D4: 2 });
  p.selectRow(3);
  p.selectRow(1, true);
  const available = () =>
    menu
      .items("context")
      .filter((item) => !item.disabled)
      .map((item) => item.id);
  expect(available()).toEqual(["insertRowsAbove", "insertRowsBelow"]);
  await expect(run("insertColumnsRight")).rejects.toThrow(/unavailable/i);
  await menu.run("insertRowsAbove", "context");
  expect(label()).toBe("2:4");
  expect(read("A5")).toBe(1);
  p.selectColumn(1);
  p.selectColumn(2, true);
  expect(available()).toEqual(["insertColumnsLeft", "insertColumnsRight"]);
  await expect(run("insertRowsAbove")).rejects.toThrow(/unavailable/i);
  await run("insertColumnsLeft");
  expect(label()).toBe("B:C");
  expect(read("F7")).toBe(2);
  expect(p.getSnapshot().wholeColumns).toBe(true);
  p.undo();
  expect(label()).toBe("B:C");
});
it("counts a merged endpoint once at its full extent and blocks a split far from the selection", async () => {
  const { editor, select, label, run, read } = setup({ B2: 3, F4: 5 });
  editor.applyLayout(0, [{ kind: "merge", ...at("B2"), rows: 2, columns: 2 }]);
  select("C3");
  await run("insertRowsBelow");
  expect(label()).toBe("B4:C5");
  expect(read("F6")).toBe(5);
  select("F3");
  await expect(run("insertRowsAbove")).rejects.toThrow(/merge/i);
  expect(editor.getChangeRevision()).toBe(2);
});
it("keeps the active public reference preview after a private no-op and rejection", async () => {
  const { editor, select, run, label, read } = setup({ A2: 2 });
  const current = editor.previewReferences({
    kind: "insert",
    axis: "row",
    sheetId: "s",
    before: 1,
    revision: 0,
  });
  select("B10", "C11");
  await run("insertRowsBelow");
  expect(label()).toBe("B12:C13");
  expect(editor.getChangeRevision()).toBe(0);
  select("XFD1048576");
  await expect(run("insertRowsBelow")).rejects.toThrow(/outside|last/i);
  await expect(run("insertColumnsRight")).rejects.toThrow(/outside|last/i);
  editor.commitReferences(current.token);
  expect(read("A3")).toBe(2);
});
it("makes a public preview stale on a real insert without replacing its token", async () => {
  const { editor, run } = setup({ A2: 2 });
  const current = editor.previewReferences({
    kind: "insert",
    axis: "row",
    sheetId: "s",
    before: 1,
    revision: 0,
  });
  await run("insertRowsAbove");
  expect(() => editor.commitReferences(current.token)).toThrow(/stale/i);
});
it("keeps drafts, paste previews, untrusted views, copies and stale command targets protected", async () => {
  const { editor, p, run, select } = setup({ A1: "Sales" });
  const plain = createWorkbookPresenter(editor);
  const tools = insertionTools();
  const menu = createWorksheetMenus(
    plain,
    {},
    { bar: [tools.group], commands: tools.commands },
  );
  expect(menu.items("bar").every((i) => i.disabled)).toBe(true);
  const ctx = {
    origin: "bar" as const,
    snapshot: p.getSnapshot(),
    presenter: p,
  };
  const op = tools.commands[0];
  expect(() => op.run({ ...ctx, presenter: { ...p } })).toThrow();
  select("A2");
  expect(() => op.run(ctx)).toThrow();
  p.draft("tea");
  await expect(run("insertRowsAbove")).rejects.toThrow(/unavailable/i);
  expect(p.getSnapshot().draft).toBe("tea");
  p.cancel();
  p.previewPaste("Coffee");
  await expect(run("insertRowsAbove")).rejects.toThrow(/unavailable/i);
  expect(p.getSnapshot().mode).toBe("review");
  expect(editor.canUndo()).toBe(false);
});
it("enforces formula authority for an affected owner, including a stationary dependent", async () => {
  const { editor, run, select, read } = setup(
    { A1: { formula: "A4" }, A4: 2, B1: 3 },
    false,
  );
  select("A4");
  await expect(run("insertRowsAbove")).rejects.toThrow(/formula/i);
  expect(editor.getChangeRevision()).toBe(0);
  select("B1");
  await run("insertColumnsLeft");
  expect(read("C1")).toBe(3);
  expect(read("A1")).toEqual({ formula: "A4" });
});
it("honors host metadata, cell permissions and validator vetoes", async () => {
  for (const unsupportedMetadata of [true, false]) {
    const { run, editor } = setup({ A1: 3 }, true, {
      unsupportedMetadata,
      version: () => 0,
      allow: () => unsupportedMetadata,
    });
    await expect(run("insertRowsAbove")).rejects.toThrow(/protected|metadata/i);
    expect(editor.getChangeRevision()).toBe(0);
  }
  const { editor, p, run } = setup({ A1: 2 });
  editor.registerValidator(() => {
    expect(() => p.select(at("C4"))).toThrow(/progress/i);
    return [{ code: "policy", field: "position", message: "blocked" }];
  });
  await expect(run("insertRowsBelow")).resolves.toBeUndefined();
  await expect(run("insertRowsAbove")).resolves.toBeUndefined();
  p.select(at("A1"));
  await expect(run("insertRowsAbove")).rejects.toThrow(/blocked/i);
  expect(editor.getChangeRevision()).toBe(0);
});
it.each(["navigate", "draft", "close"])(
  "preserves listener decisions after publication (%s)",
  async (action) => {
    const { p, run, editor, read } = setup({ A2: 2 });
    editor.subscribe(() => {
      if (action === "close") return p.dispose();
      p.select(at("C4"));
      if (action === "draft") p.draft("hello");
    });
    await run("insertRowsBelow");
    expect(read("A3")).toBe(2);
    if (action !== "close") {
      expect(p.getSnapshot().selection).toEqual(parseAddress("C4"));
      if (action === "draft") expect(p.getSnapshot().draft).toBe("hello");
    }
  },
);
it("preserves a listener moving the perpendicular focus inside the same inserted row", async () => {
  const { p, label, run } = setup({ A5: 3 });
  p.selectRow(0);
  p.selectRow(1, true);
  const stop = p.subscribe(() => {
    if (label() !== "3:3") return;
    stop();
    p.select(at("D3"));
    p.selectRow(2);
  });
  await run("insertRowsBelow");
  expect(label()).toBe("3:3");
  expect(p.getSnapshot().selection).toEqual(parseAddress("D3"));
  expect(p.getSnapshot().extent).toEqual(parseAddress("D3"));
});
it("clears stale merge notices after an insertion at the original position", async () => {
  const { p, editor, run, label } = setup({ C1: "Title" });
  editor.applyLayout(0, [{ kind: "merge", ...at("C1"), rows: 2, columns: 1 }]);
  expect(p.selectRow(0)).toBe(false);
  expect(p.getSnapshot().error).toMatch(/merged/);
  await run("insertRowsAbove");
  expect(label()).toBe("A1");
  expect(p.getSnapshot().error).toBe("");
  expect(editor.getWorkbook().layout![0]).toMatchObject({ row: 1 });
});
