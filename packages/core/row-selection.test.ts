import { expect, it } from "vitest";
import {
  appearanceAt,
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  copySelection,
  copyWorksheetText,
  createFormulaTrace,
  formulaTools,
  numberTools,
  numberFormatAt,
  readStoredCell,
} from "./src/index.js";

const at = { sheetId: "s", column: 3, row: 4 };
function setup(last = "XFD5") {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...at, value: 0.125 },
          { row: 4, column: 1, value: { formula: "D5*2" } },
          { row: 10, column: 1, value: { formula: "SUM(D5:D6)" } },
          { row: 15, column: 1, value: { formula: last } },
        ],
      },
      { id: "other", name: "Inventory" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  p.select(at);
  return { editor, p };
}

it("keeps the active column and projects full-width row selections without enumerating their cells", () => {
  const { p, editor } = setup();
  expect(p.selectRow(4)).toBe(true);
  expect(p.getSnapshot()).toMatchObject({
    wholeRows: true,
    wholeColumns: false,
    readOnly: true,
    draft: "",
    selection: { row: 4, column: 3 },
    extent: { row: 4, column: 3 },
    range: { row: 4, column: 0, rows: 1, columns: 16384 },
    band: { count: 16384 },
  });
  const view = p.project(3, 3);
  expect(view.origin).toEqual({ row: 2, column: 1 });
  expect(view.label).toBe("5:5");
  expect(view.rows[2].cells.map((c) => c.edges)).toEqual(["tb", "tb", "tb"]);
  expect(view.rows[2].cells[2].active).toBe(true);
  expect(p.selectRow(2, true)).toBe(true);
  expect(p.project(4, 4).label).toBe("3:5");
  expect(p.getSnapshot().extent).toEqual({ row: 2, column: 3 });
  p.move(0, 1, true);
  expect(p.project(4, 4).label).toBe("3:5");
  p.move(1, 0, true);
  expect(p.project(4, 4).label).toBe("4:5");
  p.activate("other");
  expect(p.getSnapshot().wholeRows).toBe(false);
  p.selectColumn(5);
  p.activate("s");
  expect(p.project(4, 4).label).toBe("4:5");
  p.cancel();
  expect(p.project(4, 4).label).toBe("D5");
  expect(editor.getChangeRevision()).toBe(0);
});

it("selects from an ordinary anchor, resets on an axis switch and leaves on arrows, cell or extension", () => {
  const { p } = setup();
  p.extend({ row: 7, column: 8 });
  p.selectRow(10, true);
  expect(p.project(2, 2).label).toBe("5:11");
  expect(p.getSnapshot().extent.column).toBe(8);
  p.selectColumn(5, true);
  expect(p.project(3, 4).label).toBe("F:F");
  p.selectRow(13, true);
  expect(p.project(3, 4).label).toBe("14:14");
  p.move(-1, 0, false);
  expect(p.project(3, 4).label).toBe("F13");
  p.selectRow(12);
  p.extend({ row: 14, column: 7 });
  expect(p.project(3, 4).label).toBe("F13:H15");
  p.selectRow(18);
  p.select(at);
  expect(p.getSnapshot()).toMatchObject({
    wholeRows: false,
    wholeColumns: false,
    readOnly: false,
  });
});

it("clamps at worksheet edges, keeps compact headers at scale and rejects whole-sheet copy, paste and entry", () => {
  const { p, editor } = setup();
  for (const row of [0, 49999, 99999, 1048575]) {
    expect(p.selectRow(row)).toBe(true);
    expect(p.project(2, 2).label).toBe(row + 1 + ":" + (row + 1));
    expect(p.getSnapshot().selection).toEqual({ row, column: 3 });
  }
  p.move(1, 0, true);
  expect(p.project(2, 2).label).toBe("1048576:1048576");
  p.selectRow(0, true);
  expect(p.getSnapshot().band.count).toBe(1048576 * 16384);
  expect(p.getSnapshot().wholeColumns).toBe(false);
  p.move(-1, 0, true);
  expect(p.project(2, 2).label).toBe("1:1048576");
  for (const bad of [-1, 0.5, NaN, 1048576])
    expect(() => p.selectRow(bad)).toThrow();
  expect(() => copySelection(p)).toThrow(/10,000/);
  expect(() => copyWorksheetText(p)).toThrow(/10,000/);
  p.draft("9");
  expect(p.commit()).toBe(false);
  expect(p.previewPaste("2")).toBe(false);
  expect(p.getSnapshot().error).toMatch(/smaller/);
  expect(editor.history().undo).toBe(0);
});

it("preserves drafts, rejects partial merges, and drops a band if a later merge cuts it", () => {
  const { editor, p } = setup();
  p.draft("9");
  expect(p.selectRow(1)).toBe(false);
  expect(p.getSnapshot().draft).toBe("9");
  p.cancel();
  p.previewPaste("4");
  expect(p.selectRow(8)).toBe(false);
  expect(p.getSnapshot().mode).toBe("review");
  p.cancel();
  const merge = {
    ...at,
    row: 7,
    column: 0,
    rows: 2,
    columns: 1,
    kind: "merge",
  } as const;
  editor.applyLayout(0, [merge]);
  expect(p.selectRow(7)).toBe(false);
  expect(p.getSnapshot().error).toMatch(/rows.*merge/i);
  p.selectRow(6);
  expect(p.selectRow(8, true)).toBe(true);
  expect(p.project(3, 4).label).toBe("7:9");
  expect(p.selectRow(7, true)).toBe(false);
  expect(p.project(3, 4).label).toBe("7:9");
  editor.applyLayout(1, [{ ...merge, row: 8, column: 1 }]);
  expect(p.getSnapshot()).toMatchObject({
    wholeRows: false,
    error: expect.stringMatching(/rows.*merge/i),
  });
});

it("applies sparse formats through XFD, covers future inputs, preserves the default on insertion and undoes cleanly", async () => {
  const { p, editor } = setup("X5");
  const numbers = numberTools();
  const menu = createWorksheetMenus(
    p,
    {},
    { ribbon: [numbers.group], commands: numbers.commands },
  );
  p.selectRow(4);
  await menu.run("percent", "ribbon");
  expect(editor.getWorkbook().formats).toEqual([
    { sheetId: "s", row: 4, column: 0, rows: 1, columns: 16384, code: "0.0%" },
  ]);
  expect(p.project(6, 5).rows[4].cells[3].text).toBe("12.5%");
  const insertion = {
    kind: "insert",
    axis: "column",
    sheetId: "s",
    before: 7,
    revision: 1,
  } as const;
  const preview = editor.previewReferences(insertion);
  editor.commitReferences(preview.token);
  const end = { ...at, column: 16383 };
  expect(numberFormatAt(editor.getWorkbook(), end)).toBe("0.0%");
  p.undo();
  expect(numberFormatAt(editor.getWorkbook(), end)).toBe("0.0%");
  p.select(end);
  p.draft("10");
  expect(p.commit()).toBe(true);
  expect(readStoredCell(editor.getWorkbook().sheets[0], end)).toBe(0.1);
  p.undo();
  p.undo();
  expect(numberFormatAt(editor.getWorkbook(), end)).toBe("General");
});

it("keeps the AutoSum and appearance limits but traces references at both ends of a row", () => {
  const { p, editor } = setup();
  const formulas = formulaTools();
  const menu = createWorksheetMenus(
    p,
    {},
    {
      ribbon: [formulas.group, { label: "Style", items: ["bold"] }],
      commands: formulas.commands,
    },
  );
  editor.applyFormats(0, [
    { ...at, rows: 2, columns: 8192, appearance: { italic: true } },
  ]);
  p.select({ ...at, column: 1 });
  p.selectRow(4);
  p.selectRow(5, true);
  expect(p.getSnapshot().formulaDraft).toBe(false);
  const items = menu.items("ribbon");
  expect(items.find((c) => c.id === "autoSum")?.disabled).toBe(true);
  expect(menu.items("ribbon", 1).find((c) => c.id === "bold")?.disabled).toBe(
    true,
  );
  const trace = createFormulaTrace(p);
  expect(trace.read("dependents").matches.map((m) => m.owner.row)).toEqual([
    4, 10, 15,
  ]);
  trace.dispose();
});
it.each(["row", "column"])(
  "preserves the intended perpendicular position while a %s span crosses a merge",
  (axis) => {
    const { editor, p } = setup();
    const row = axis === "row";
    const start = row ? { row: 4, column: 3 } : { row: 3, column: 4 };
    const merge = row
      ? { row: 5, column: 1, rows: 1, columns: 3 }
      : { row: 1, column: 5, rows: 3, columns: 1 };
    editor.applyLayout(0, [{ sheetId: "s", kind: "merge", ...merge }]);
    p.select(start);
    if (row) p.selectRow(4);
    else p.selectColumn(4);
    const move = () => p.move(row ? 1 : 0, row ? 0 : 1, true);
    move();
    expect(p.getSnapshot().extent).toEqual({
      row: merge.row,
      column: merge.column,
    });
    move();
    expect(p.getSnapshot().extent).toEqual(
      row ? { row: 6, column: 3 } : { row: 3, column: 6 },
    );
    p.cancel();
    expect(p.getSnapshot().selection).toEqual(start);
  },
);
it.each(["select", "extend"] as const)(
  "does not let a position accessor redirect %s to a different sheet",
  (action) => {
    const { p } = setup();
    p.selectRow(4);
    expect(() =>
      p[action]({
        get row() {
          p.activate("other");
          return 812;
        },
        column: 20,
      }),
    ).toThrow(/changed/i);
    expect(p.getSnapshot().extent).toEqual({ row: 0, column: 0 });
    p.activate("s");
    expect(p.project(3, 3).label).toBe("5:5");
    expect(p.getSnapshot().extent).toEqual({ row: 4, column: 3 });
  },
);

it.each(["row", "column"])(
  "preserves small existing exceptions on a full %s as a single undoable style",
  async (axis) => {
    const { editor, p } = setup();
    const row = axis === "row";
    const menu = createWorksheetMenus(
      p,
      {},
      { ribbon: [{ label: "Font", items: ["bold", "italic"] }] },
    );
    editor.applyFormats(0, [
      {
        ...at,
        rows: 1,
        columns: 1,
        appearance: { italic: true, align: "right" },
      },
      { ...at, rows: 1, columns: 1, code: "0.0%" },
    ]);
    const stored = editor.getWorkbook().formats;
    if (row) p.selectRow(at.row);
    else p.selectColumn(at.column);
    expect(menu.items("ribbon")[1].pressed).toBe("mixed");
    await menu.run("bold", "ribbon");
    const book = editor.getWorkbook();
    expect(appearanceAt(book, at)).toEqual({
      bold: true,
      italic: true,
      align: "right",
    });
    expect(numberFormatAt(book, at)).toBe("0.0%");
    const last = row ? { ...at, column: 16383 } : { ...at, row: 1048575 };
    expect(appearanceAt(book, last)).toEqual({ bold: true });
    expect(book.formats).toHaveLength(3);
    expect(menu.items("ribbon")[0].pressed).toBe(true);
    p.undo();
    expect(editor.getWorkbook().formats).toEqual(stored);
    p.redo();
    expect(editor.getWorkbook().formats).toEqual(book.formats);
    await menu.run("italic", "ribbon");
    expect(appearanceAt(editor.getWorkbook(), last)).toEqual({
      bold: true,
      italic: true,
    });
    await menu.run("italic", "ribbon");
    expect(appearanceAt(editor.getWorkbook(), at)).toEqual({
      bold: true,
      align: "right",
    });
    p.dispose();
  },
);
it("keeps the original band defaults through finite exceptions and a column insertion", async () => {
  const { editor, p } = setup("X5");
  const menu = createWorksheetMenus(
    p,
    {},
    { ribbon: [{ label: "Font", items: ["bold"] }] },
  );
  editor.applyFormats(0, [
    {
      ...at,
      column: 0,
      rows: 1,
      columns: 16384,
      appearance: { color: "#143975" },
    },
    {
      ...at,
      column: 5000,
      rows: 1,
      columns: 7000,
      appearance: { italic: true },
    },
    {
      ...at,
      row: 5,
      column: 2,
      rows: 1,
      columns: 3,
      appearance: { align: "right" },
    },
  ]);
  p.selectRow(4);
  p.selectRow(5, true);
  expect(menu.items("ribbon")[0].disabled).toBe(false);
  await menu.run("bold", "ribbon");
  expect(editor.getWorkbook().formats).toHaveLength(4);
  const plan = editor.previewReferences({
    kind: "insert",
    axis: "column",
    sheetId: "s",
    before: 0,
    revision: 2,
  });
  editor.commitReferences(plan.token);
  const book = editor.getWorkbook();
  expect(appearanceAt(book, { ...at, column: 0 })).toEqual({
    color: "#143975",
    bold: true,
  });
  expect(appearanceAt(book, { ...at, column: 5000 })).toEqual({
    color: "#143975",
    bold: true,
  });
  expect(appearanceAt(book, { ...at, column: 5001 })).toEqual({
    italic: true,
    bold: true,
  });
  expect(appearanceAt(book, { ...at, row: 5, column: 16383 })).toEqual({
    bold: true,
  });
  expect(appearanceAt(book, { ...at, row: 5, column: 3 })).toEqual({
    bold: true,
    align: "right",
  });
  p.dispose();
});
it("never inverts a finite style into a huge row default to meet an exception limit", () => {
  const { editor, p } = setup();
  editor.applyFormats(0, [
    { ...at, column: 0, rows: 1, columns: 10001, appearance: { italic: true } },
  ]);
  p.selectRow(at.row);
  const menu = createWorksheetMenus(
    p,
    {},
    { ribbon: [{ label: "Font", items: ["bold"] }] },
  );
  expect(menu.items("ribbon")[0].disabled).toBe(true);
  p.dispose();
});
it("disables whole-row styling if reapplying defaults would split a vertical merge", () => {
  const { editor, p } = setup();
  editor.applyFormats(0, [
    {
      ...at,
      column: 0,
      row: 6,
      rows: 1,
      columns: 16384,
      appearance: { italic: true },
    },
    {
      ...at,
      column: 0,
      row: 7,
      rows: 1,
      columns: 1,
      appearance: { italic: true },
    },
  ]);
  editor.applyLayout(1, [
    { sheetId: "s", column: 0, row: 6, rows: 2, columns: 1, kind: "merge" },
  ]);
  p.selectRow(5);
  p.selectRow(7, true);
  const menu = createWorksheetMenus(
    p,
    {},
    { ribbon: [{ label: "Font", items: ["bold"] }] },
  );
  expect(menu.items("ribbon")[0].disabled).toBe(true);
  p.dispose();
});
