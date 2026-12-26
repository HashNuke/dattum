import { expect, it, vi } from "vitest";
import {
  createCalculation,
  createWorkbook,
  createWorkbookEditor,
  createDirtyTracker,
  parseAddress,
  readStoredCell,
  storedCells,
  numberFormatAt,
  appearanceAt,
  columnWidthAt,
  mergeAt,
  type StoredValue,
  type WorkbookEditor,
  type Insertion,
  type Calculation,
} from "./src/index.js";

const at = (a: string, sheetId = "s") => ({ ...parseAddress(a), sheetId });
const cell = (a: string, value: StoredValue) => ({ ...parseAddress(a), value });
const rows = {
  kind: "insert",
  axis: "row",
  before: 1,
  count: 2,
  sheetId: "s",
  revision: 0,
} as const;
const cols = { ...rows, axis: "column", before: 0 } as const;
function setup(
  values: Record<string, StoredValue>,
  others: Record<string, StoredValue> = {},
) {
  const source = (
    id: string,
    name: string,
    map: Record<string, StoredValue>,
  ) => ({
    id,
    name,
    cells: Object.entries(map).map(([a, v]) => cell(a, v)),
  });
  const editor = createWorkbookEditor(
    createWorkbook([
      source("s", "Sales", values),
      source("r", "Report", others),
    ]),
  );
  const book = editor.getWorkbook;
  const read = (a: string, sheet = 0) =>
    readStoredCell(book().sheets[sheet], at(a));
  const insert = (op: Insertion) =>
    editor.commitReferences(editor.previewReferences(op).token);
  return { editor, book, read, insert };
}
// Compare the live observers with a calculation rebuilt from the stored document.
function compare(editor: WorkbookEditor, calc: Calculation) {
  const book = editor.getWorkbook();
  const fresh = createCalculation(editor);
  try {
    for (const sheet of book.sheets) {
      for (const { row, column, value } of storedCells(sheet)) {
        if (typeof value !== "object" || !("formula" in value)) continue;
        const owner = { sheetId: sheet.id, row, column };
        expect(calc.read(owner)).toEqual(fresh.read(owner));
        expect(calc.dependencies().precedents(owner, book.revision)).toEqual(
          fresh.dependencies().precedents(owner, book.revision),
        );
      }
    }
  } finally {
    fresh.dispose();
  }
}
it("matches the two-row then two-column Calc example including mixed anchors and range expansion", () => {
  const { editor, read, insert } = setup({
    A1: 2,
    A2: 3,
    A3: 4,
    B1: { formula: "$A1+A$2+$A$3" },
    B2: { formula: "SUM(A1:A3)" },
  });
  const calc = createCalculation(editor);
  const changed = vi.fn();
  editor.subscribeChanges(changed);
  const dirty = createDirtyTracker(editor);
  const preview = editor.previewReferences(rows);
  expect(preview.moved).toBe(3);
  expect(preview.formulas).toContainEqual({
    from: at("B2"),
    to: at("B4"),
    before: "SUM(A1:A3)",
    after: "SUM(A1:A5)",
  });
  expect(read("A2")).toBe(3);
  const revision = editor.commitReferences(preview.token);
  expect(changed).toHaveBeenCalledTimes(1);
  expect(read("B1")).toEqual({ formula: "$A1+A$4+$A$5" });
  expect(read("B4")).toEqual({ formula: "SUM(A1:A5)" });
  expect([read("A2"), read("A3"), read("A4"), read("A5")]).toEqual([
    undefined,
    undefined,
    3,
    4,
  ]);
  expect(dirty.hasCell(at("A4"))).toBe(true);
  compare(editor, calc);
  insert({ ...cols, revision });
  expect(read("D1")).toEqual({ formula: "$C1+C$4+$C$5" });
  expect(read("D4")).toEqual({ formula: "SUM(C1:C5)" });
  expect(calc.read(at("D4"))).toBe(9);
  editor.apply(2, [{ ...at("C2"), value: 7 }]);
  expect(calc.read(at("D4"))).toBe(16);
  expect(calc.read(at("D1"))).toBe(9);
  compare(editor, calc);
  for (let i = 0; i < 3; i++) {
    editor.undo();
    compare(editor, calc);
  }
  expect(dirty.hasCell(at("A4"))).toBe(false);
  expect(calc.read(at("B2"))).toBe(9);
  for (let i = 0; i < 3; i++) {
    editor.redo();
    compare(editor, calc);
  }
  expect(editor.getStructureRevision()).toBe(6);
  expect(calc.read(at("D4"))).toBe(16);
  calc.dispose();
  dirty.dispose();
});
it("moves owners independently of direct, reversed, whole-axis, dynamic and cross-sheet references", () => {
  const { editor, read, insert } = setup(
    {
      A1: 7,
      A2: 4,
      B2: { formula: "SUM(A2:A1)" },
      C2: { formula: "SUM(A:A)" },
      D2: { formula: 'INDIRECT("A2")' },
    },
    {
      A1: { formula: "Sales!$A$2" },
      B1: { formula: "SUM(Sales!2:2)" },
      C1: { formula: "A2" },
    },
  );
  const calc = createCalculation(editor);
  insert({ ...rows, count: 3 });
  expect(read("B5")).toEqual({ formula: "SUM(A5:A1)" });
  expect(read("C5")).toEqual({ formula: "SUM(A:A)" });
  expect(read("D5")).toEqual({ formula: 'INDIRECT("A2")' });
  expect(read("A1", 1)).toEqual({ formula: "Sales!$A$5" });
  expect(read("B1", 1)).toEqual({ formula: "SUM(Sales!5:5)" });
  expect(read("C1", 1)).toEqual({ formula: "A2" });
  const consumers = (area: string) =>
    calc
      .dependencies()
      .dependents({
        sheetId: "s",
        area,
        match: "exact",
        revision: editor.getChangeRevision(),
        limit: 10,
      })
      .matches.map((m) => m.owner);
  expect(consumers("A5")).toContainEqual(at("A1", "r"));
  expect(consumers("A2")).not.toContainEqual(at("A1", "r"));
  compare(editor, calc);
  editor.undo();
  expect(consumers("A2")).toContainEqual(at("A1", "r"));
  expect(consumers("A5")).not.toContainEqual(at("A1", "r"));
  editor.redo();
  compare(editor, calc);
  calc.dispose();
});
it("moves format defaults, interior exceptions, stored widths and merges as a unit", () => {
  const { editor, book, insert } = setup({ B1: "Heading" });
  editor.applyFormats(0, [
    { ...at("A1"), rows: 1, columns: 16384, appearance: { bold: true } },
    { ...at("A2"), rows: 3, columns: 2, code: "0.0%" },
    { ...at("D1"), rows: 1048576, columns: 1, code: "0.00" },
  ]);
  editor.applyLayout(1, [
    { kind: "merge", ...at("B1"), rows: 1, columns: 2 },
    { kind: "width", sheetId: "s", column: 1, pixels: 165 },
  ]);
  const before = book();
  insert({ ...cols, revision: 2, before: 1, count: 3 });
  expect(mergeAt(book(), at("F1"))).toMatchObject({ column: 4, columns: 2 });
  expect(columnWidthAt(book(), "s", 4)).toBe(165);
  expect(numberFormatAt(book(), at("C2"))).toBe("0.0%");
  expect(numberFormatAt(book(), at("G1048576"))).toBe("0.00");
  expect(appearanceAt(book(), at("XFD1"))?.bold).toBe(true);
  const after = book();
  editor.undo();
  expect(book().formats).toEqual(before.formats);
  expect(book().layout).toEqual(before.layout);
  editor.redo();
  expect(book().formats).toEqual(after.formats);
  expect(book().layout).toEqual(after.layout);
});
it.each([
  0,
  -1,
  1.5,
  NaN,
  Infinity,
  Number.MAX_SAFE_INTEGER,
  1048576,
  null,
  "2",
])("rejects count %s and keeps history", (count) => {
  const { editor } = setup({ A2: 1 });
  expect(() =>
    editor.previewReferences({ ...rows, count: count as number }),
  ).toThrow(/insertion/i);
  expect(editor.canUndo()).toBe(false);
});
it("captures a mutable count once and applies the same count at commit", () => {
  const { editor, read } = setup({ A2: 5 });
  const count = vi.fn(() => 3);
  const p = editor.previewReferences({
    ...rows,
    get count() {
      return count();
    },
  });
  count.mockReturnValue(4);
  editor.commitReferences(p.token);
  expect(count).toHaveBeenCalledTimes(1);
  expect(read("A5")).toBe(5);
});
it("protects the last coordinate across data, references to blanks, finite formats, merges and widths", () => {
  for (const type of ["value", "reference", "format", "merge", "width"]) {
    const { editor, book } = setup(
      type === "value"
        ? { XFC1: 1 }
        : type === "reference"
          ? { A1: { formula: "XFC1" } }
          : {},
    );
    if (type === "format")
      editor.applyFormats(0, [
        { ...at("XFC1"), rows: 1, columns: 1, code: "0.0%" },
      ]);
    if (type === "width")
      editor.applyLayout(0, [
        { kind: "width", sheetId: "s", column: 16382, pixels: 100 },
      ]);
    if (type === "merge")
      editor.applyLayout(0, [
        { kind: "merge", ...at("XFB1"), rows: 1, columns: 2 },
      ]);
    const before = book();
    expect(() =>
      editor.previewReferences({ ...cols, revision: before.revision }),
    ).toThrow();
    expect(book()).toBe(before);
  }
});
it("preserves redo for real no-ops, with the correct behavior at a referenced blank boundary", () => {
  const { editor, read, insert } = setup({ B1: { formula: "SUM(A1:A10)" } });
  insert({ ...rows, before: 9 });
  expect(read("B1")).toEqual({ formula: "SUM(A1:A12)" });
  editor.undo();
  const before = editor.history();
  const result = insert({ ...rows, before: 10, revision: 2 });
  expect(result).toBe(2);
  expect(editor.history()).toEqual(before);
  expect(editor.redo()).toBe(true);
  expect(read("B1")).toEqual({ formula: "SUM(A1:A12)" });
});
it("vetoes a moved or rewritten cache including cross-sheet dependents while allowing an unrelated cache", () => {
  const value = { formula: "1+2", cached: 3 };
  for (const { editor } of [
    setup({ A2: value }),
    setup({ A1: { formula: "A2", cached: 1 } }),
    setup({}, { A1: { formula: "Sales!A2", cached: 1 } }),
  ]) {
    expect(() => editor.previewReferences(rows)).toThrow(/cache/i);
    expect(editor.getChangeRevision()).toBe(0);
  }
  const { insert, read } = setup({ A1: value, A3: 4 });
  insert(rows);
  expect(read("A1")).toEqual(value);
});
it("checks a protected dependent on another sheet and rechecks every affected coordinate on undo", () => {
  const { editor, book, read } = setup(
    { A2: 2, A3: 3, A4: 4 },
    { C5: { formula: "Sales!A4+1" } },
  );
  let allowed = false;
  const policy = {
    version: () => 0,
    allow: ({ sheetId }: { sheetId: string }) => allowed || sheetId === "s",
  };
  const before = book();
  expect(() => editor.previewReferences(rows, policy)).toThrow(/protected/i);
  expect(book()).toBe(before);
  allowed = true;
  const preview = editor.previewReferences(rows, policy);
  editor.commitReferences(preview.token);
  expect(read("C5", 1)).toEqual({ formula: "Sales!A6+1" });
  allowed = false;
  expect(() => editor.undo()).toThrow(/protected/i);
  expect(read("C5", 1)).toEqual({ formula: "Sales!A6+1" });
  allowed = true;
  editor.undo();
  expect(read("A4")).toBe(4);
  expect(read("C5", 1)).toEqual({ formula: "Sales!A4+1" });
});
it("matches a dense model with gaps, repeated values and overlapping destinations for both axes", () => {
  for (const axis of ["row", "column"] as const) {
    for (const count of [1, 2, 3, 7, 32]) {
      const input = Array.from({ length: 24 }, (_, i) =>
        i % 5 === 1 ? undefined : i % 3,
      );
      const get = (i: number) => ({ row: 0, column: 0, [axis]: i });
      const editor = createWorkbookEditor(
        createWorkbook([
          {
            id: "s",
            name: "Sales",
            cells: input.flatMap((v, i) =>
              v === undefined ? [] : [{ ...get(i), value: v }],
            ),
          },
        ]),
      );
      const values = () =>
        Array.from(
          {
            length:
              editor.getWorkbook().sheets[0][
                axis === "row" ? "rows" : "columns"
              ],
          },
          (_, i) => readStoredCell(editor.getWorkbook().sheets[0], get(i)),
        );
      const expected = input.slice();
      expected.splice(2, 0, ...Array(count).fill(undefined));
      const review = editor.previewReferences({
        ...rows,
        before: 2,
        axis,
        count,
      });
      editor.commitReferences(review.token);
      expect(values()).toEqual(expected);
      editor.undo();
      expect(values()).toEqual(input);
      editor.redo();
      expect(values()).toEqual(expected);
    }
  }
});
it("limits disjoint moves by unique writes before visiting later formulas", () => {
  function* dense(extra: boolean) {
    for (let row = 0; row < 250; row++)
      for (let column = 0; column < 1000; column++)
        yield { row, column, value: 1 };
    if (extra) {
      yield { row: 249, column: 1000, value: 2 };
      // Never parse this later owner after the 250,001st disjoint move.
      yield { row: 249, column: 1001, value: { formula: "?" } };
    }
  }
  const preview = (extra: boolean) => {
    const editor = createWorkbookEditor(
      createWorkbook([{ id: "s", name: "Sales", cells: dense(extra) }]),
    );
    try {
      return editor.previewReferences({ ...rows, before: 0, count: 250 });
    } finally {
      expect(editor.getChangeRevision()).toBe(0);
    }
  };
  expect(preview(false).moved).toBe(250000);
  expect(() => preview(true)).toThrow(/500000/);
}, 20000);
