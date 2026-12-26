import { it, expect, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createCalculation,
  parseAddress,
  storedCells,
  readStoredCell,
  createDirtyTracker,
  numberFormatAt,
  columnWidthAt,
  mergeAt,
  reviewDeletion,
  type StoredValue,
  type ReferencePolicy,
  type WorkbookEditor,
  type Calculation,
} from "./src/index.js";
const at = (pos: string, sheetId = "s") => ({ ...parseAddress(pos), sheetId });
function setup(
  source: Record<string, StoredValue> = {},
  report: Record<string, StoredValue> = {},
  formulas = true,
) {
  const sheet = (
    id: string,
    name: string,
    map: Record<string, StoredValue>,
  ) => ({
    id,
    name,
    cells: Object.entries(map).map(([name, value]) => ({
      ...parseAddress(name),
      value,
    })),
  });
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas,
    workbook: createWorkbook([
      sheet("s", "Sales", source),
      sheet("o", "Other", report),
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const select = (a: string, b?: string) => {
    p.select(at(a));
    if (b) p.extend(at(b));
  };
  const review = (axis: "row" | "column" = "row", policy?: ReferencePolicy) =>
    reviewDeletion(p, axis, policy);
  return {
    editor,
    p,
    select,
    review,
    read: (name: string, idx = 0) =>
      readStoredCell(editor.getWorkbook().sheets[idx], parseAddress(name)),
    value: (name: string, sheet = "s") =>
      p.getSnapshot().calculated?.(at(name, sheet)),
  };
}
function compare(editor: WorkbookEditor, calc: Calculation) {
  const book = editor.getWorkbook(),
    fresh = createCalculation(editor);
  try {
    for (const sheet of book.sheets)
      for (const { row, column, value } of storedCells(sheet)) {
        if (typeof value !== "object" || !("formula" in value)) continue;
        const owner = { sheetId: sheet.id, row, column };
        expect(calc.read(owner)).toEqual(fresh.read(owner));
        expect(calc.dependencies().precedents(owner, book.revision)).toEqual(
          fresh.dependencies().precedents(owner, book.revision),
        );
      }
  } finally {
    fresh.dispose();
  }
}
it("matches independent Calc deletions, with an explicit one-use decision per axis", () => {
  const { p, editor, review, read, value, select } = setup({
    A1: 100,
    B3: 20,
    C1: 2,
    C2: 7,
    C3: 11,
    C4: 3,
    C5: 4,
    D1: { formula: "$C1+C$4+$C$5" },
    D4: { formula: "SUM(C1:C5)" },
  });
  const calc = createCalculation(editor);
  const changed = vi.fn();
  editor.subscribeChanges(changed);
  const dirty = createDirtyTracker(editor);
  select("B3", "B2");
  const first = review();
  expect(Object.isFrozen(first.summary)).toBe(true);
  expect(first.summary).toMatchObject({
    revision: 0,
    axis: "row",
    start: 1,
    count: 2,
    sheetId: "s",
    sheetName: "Sales",
    changed: true,
    removed: 3,
    outside: 2,
    rewrittenFormulas: 2,
    movedFormulas: 1,
  });
  expect(editor.getChangeRevision()).toBe(0);
  expect(first.commit(true)).toBe(1);
  expect(() => first.commit(true)).toThrow(/expired/i);
  expect(changed).toHaveBeenCalledTimes(1);
  expect(editor.getStructureRevision()).toBe(1);
  expect(read("D1")).toEqual({ formula: "$C1+C$2+$C$3" });
  expect(read("D2")).toEqual({ formula: "SUM(C1:C3)" });
  expect(value("D2")).toBe(9);
  compare(editor, calc);
  p.selectColumn(1);
  p.selectColumn(0, true);
  const second = review("column");
  expect(second.summary).toMatchObject({
    removed: 1,
    outside: 0,
    axis: "column",
    count: 2,
    start: 0,
  });
  expect(second.commit(true)).toBe(2);
  expect(read("B1")).toEqual({ formula: "$A1+A$2+$A$3" });
  expect(read("B2")).toEqual({ formula: "SUM(A1:A3)" });
  expect(value("B2")).toBe(9);
  expect(p.getSnapshot().wholeColumns).toBe(true);
  expect(editor.history().undo).toBe(2);
  compare(editor, calc);
  editor.undo();
  compare(editor, calc);
  expect(value("D2")).toBe(9);
  editor.undo();
  compare(editor, calc);
  expect(value("D4")).toBe(27);
  expect(editor.getStructureRevision()).toBe(4);
  expect(dirty.getSnapshot().count).toBe(0);
  editor.redo();
  editor.redo();
  compare(editor, calc);
  editor.apply(6, [{ ...at("A2"), value: 5 }]);
  expect(value("B1")).toBe(11);
  expect(value("B2")).toBe(11);
  calc.dispose();
  dirty.dispose();
});
it("rebuilds dynamic, cross-sheet and invalidated dependencies and supports a later insert and delete", () => {
  const { p, editor, review, read, value, select } = setup(
    {
      A1: 2,
      A2: 5,
      A3: 9,
      A4: 11,
      B1: { formula: 'INDIRECT("A2")' },
      B2: { formula: "A1+A2" },
      B3: { formula: "SUM(A3:A1)" },
    },
    {
      A1: { formula: "Sales!A2" },
      B1: { formula: "SUM(Sales!A:A)" },
      C1: { formula: "Sales!A4" },
    },
  );
  const calc = createCalculation(editor);
  const dependents = (area: string) =>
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
  expect(dependents("A2")).toContainEqual(at("A1", "o"));
  select("A2");
  const a = review();
  expect(a.summary).toMatchObject({
    brokenFormulas: 1,
    brokenReferences: 1,
    removedFormulas: 1,
    dynamicFormulas: 1,
    unchangedFormulas: 1,
  });
  a.commit(true);
  expect(dependents("A2")).not.toContainEqual(at("A1", "o"));
  expect(dependents("A2")).toContainEqual(at("B1"));
  expect(dependents("A3")).toContainEqual(at("C1", "o"));
  expect(read("A1", 1)).toEqual({ formula: "#REF!" });
  expect(value("A1", "o")).toEqual({ error: "#REF!" });
  expect(value("B1", "o")).toBe(22);
  expect(value("B1")).toBe(9);
  expect(read("B2")).toEqual({ formula: "SUM(A2:A1)" });
  compare(editor, calc);
  p.undo();
  compare(editor, calc);
  expect(dependents("A2")).toContainEqual(at("A1", "o"));
  expect(value("A1", "o")).toBe(5);
  p.redo();
  compare(editor, calc);
  editor.commitReferences(
    editor.previewReferences({
      kind: "insert",
      axis: "row",
      sheetId: "s",
      before: 1,
      revision: 3,
    }).token,
  );
  select("A2");
  review().commit(true);
  expect(value("A1", "o")).toEqual({ error: "#REF!" });
  compare(editor, calc);
  calc.dispose();
});
it("validates the final layout and all values together in both directions", () => {
  const { editor, select, review, read } = setup({
    B1: "Lost",
    C1: "covered after shift",
    D1: "Heading",
    D3: 4,
  });
  editor.applyLayout(0, [
    { ...at("D1"), kind: "merge", columns: 2, rows: 1 },
    { kind: "width", sheetId: "s", column: 3, pixels: 122 },
  ]);
  editor.applyFormats(1, [{ ...at("C3"), columns: 3, rows: 1, code: "0.0%" }]);
  const book = editor.getWorkbook;
  const old = book();
  select("C3", "B3");
  const review1 = review("column");
  expect(review1.summary.geometry).toMatchObject({
    shiftedLayout: 2,
    clippedFormats: 1,
  });
  const validate = vi.fn(() => []);
  const stop = editor.registerValidator(validate);
  review1.commit(true);
  expect(validate).toHaveBeenCalledTimes(1);
  expect(read("B1")).toBe("Heading");
  expect(read("C1")).toBeUndefined();
  expect(mergeAt(book(), at("C1"))?.column).toBe(1);
  expect(numberFormatAt(book(), at("B3"))).toBe("0.0%");
  expect(columnWidthAt(book(), "s", 1)).toBe(122);
  const after = book();
  editor.undo();
  expect(book()).toEqual({ ...old, revision: 4 });
  editor.redo();
  expect(book()).toEqual({ ...after, revision: 5 });
  expect(validate).toHaveBeenCalledTimes(3);
  stop();
  select("B1");
  const merged = review("column");
  expect(merged.summary).toMatchObject({
    count: 2,
    geometry: { removedMerges: 1, removedWidths: 1 },
  });
  merged.commit(true);
  expect(book().layout).toEqual([]);
  editor.undo();
  expect(book().layout).toEqual(after.layout);
});
it("takes only literal true, expires decisions and keeps independent insertion reviews intact", () => {
  const { editor, p, review, read } = setup({ A1: 1, A2: 2 });
  const separate = editor.previewReferences({
    kind: "insert",
    axis: "column",
    before: 0,
    sheetId: "s",
    revision: 0,
  });
  for (const approve of [false, null, 1, "yes", {}, Promise.resolve(true)]) {
    const first = review();
    expect(first.commit(approve as boolean)).toBeUndefined();
    expect(() => first.commit(true)).toThrow(/expired/i);
  }
  const first = review(),
    second = review();
  expect(() => first.commit(true)).toThrow(/expired/i);
  second.cancel();
  second.cancel();
  expect(() => second.commit(true)).toThrow(/expired/i);
  expect(editor.history()).toEqual({ undo: 0, redo: 0, cells: 0 });
  expect(p.getSnapshot().revision).toBe(0);
  editor.commitReferences(separate.token);
  expect(read("B1")).toBe(1);
});
it("protects the precise worksheet visit, selection, authorization and revision while reviewing", () => {
  for (const change of [
    "navigate",
    "away",
    "revision",
    "policy",
    "dispose",
    "draft",
    "validator",
  ]) {
    const { p, editor, review, read, select } = setup({ A1: 1, A2: 2 });
    let version = 1;
    const proposal = review("row", {
      version: () => version,
      allow: () => true,
    });
    if (change === "navigate") {
      select("B2");
      select("A1");
    }
    if (change === "away") {
      p.activate("o");
      p.activate("s");
    }
    if (change === "revision") editor.apply(0, [{ ...at("D2"), value: 5 }]);
    if (change === "policy") version++;
    if (change === "dispose") p.dispose();
    if (change === "draft") p.draft("pending");
    if (change === "validator")
      editor.registerValidator(() => {
        throw Error("blocked");
      });
    expect(() => proposal.commit(true)).toThrow();
    expect(() => proposal.commit(true)).toThrow(/expired/i);
    expect(read("A1")).toBe(1);
    expect(editor.getStructureRevision()).toBe(0);
  }
});
it("refuses a copied or untrusted presenter, edit, paste, invalid axis and the perpendicular band", () => {
  const { editor, p, review } = setup({ A1: 1 });
  expect(() => reviewDeletion(createWorkbookPresenter(editor), "row")).toThrow(
    /unavailable/i,
  );
  expect(() => reviewDeletion({ ...p }, "row")).toThrow(/unavailable/i);
  expect(() => review("bad" as "row")).toThrow();
  p.draft("pending");
  expect(() => review()).toThrow(/edit/i);
  p.cancel();
  p.previewPaste("2\t3");
  expect(() => review()).toThrow(/paste/i);
  p.cancel();
  p.selectRow(0);
  expect(() => review("column")).toThrow(/columns/i);
  p.selectColumn(0);
  expect(() => review("row")).toThrow(/rows/i);
  const scalar = setup({ A1: { formula: "1" } }, {}, false);
  expect(() => scalar.review()).toThrow(/formula editing/i);
});
it("rechecks permissions before commit and each replay including the formerly empty destination", () => {
  const { editor, select, read, review } = setup({ A3: 2 });
  select("B2");
  let blocked = false;
  const policy: ReferencePolicy = {
    version: () => 1,
    allow: (c, action) =>
      !(blocked && c.column === 0 && c.row === 1 && action === "write"),
  };
  const proposal = review("row", policy);
  blocked = true;
  expect(() => proposal.commit(true)).toThrow(/protected/i);
  blocked = false;
  review("row", policy).commit(true);
  expect(read("A2")).toBe(2);
  blocked = true;
  expect(() => editor.undo()).toThrow(/protected/i);
  expect(editor.getChangeRevision()).toBe(1);
  blocked = false;
  editor.undo();
  blocked = true;
  expect(() => editor.redo()).toThrow(/protected/i);
  blocked = false;
  editor.redo();
  expect(read("A2")).toBe(2);
  expect(editor.getStructureRevision()).toBe(3);
});
it("stops a validator cancelling its own review or changing its policy just before publication", () => {
  for (const action of ["cancel", "policy", "interleave"]) {
    const { editor, review } = setup({ A1: 1 });
    let version = 0;
    const r = review("row", { version: () => version, allow: () => true });
    editor.registerValidator(() => {
      if (action === "cancel") r.cancel();
      else if (action === "policy") version++;
      else review();
      return [];
    });
    expect(() => r.commit(true)).toThrow();
    expect(editor.getChangeRevision()).toBe(0);
  }
});
it("does not expire redo for unused lines and keeps existing public previews through a refusal", () => {
  const { editor, select, review } = setup({ A1: 1 });
  editor.apply(0, [{ ...at("B1"), value: 3 }]);
  editor.undo();
  select("D50");
  const result = review();
  expect(result.summary).toMatchObject({
    changed: false,
    clearsRedo: false,
    mayExpireUndo: false,
  });
  expect(result.commit(true)).toBe(2);
  expect(editor.canRedo()).toBe(true);
  expect(editor.getStructureRevision()).toBe(0);
  select("A1");
  expect(review().summary.clearsRedo).toBe(true);
  expect(editor.redo()).toBe(true);
});
it("supports a metadata-only delete in a fully blank worksheet with reversible history", () => {
  const { editor, p, review } = setup();
  editor.applyLayout(0, [
    { kind: "width", sheetId: "s", column: 0, pixels: 152 },
  ]);
  const pending = review("column");
  expect(pending.summary).toMatchObject({
    changed: true,
    removed: 0,
    moved: 0,
    geometry: { removedWidths: 1 },
  });
  expect(pending.commit(true)).toBe(2);
  expect(editor.getWorkbook().layout).toEqual([]);
  p.undo();
  expect(columnWidthAt(editor.getWorkbook(), "s", 0)).toBe(152);
});
it("never overrides a publication subscriber's new focus or follow-up draft", () => {
  const { p, editor, review, select } = setup({ A1: 1, A2: 2 });
  const off = editor.subscribe(() => {
    off();
    select("C7");
    p.draft("next");
  });
  expect(review().commit(true)).toBe(1);
  expect(p.getSnapshot()).toMatchObject({
    mode: "edit",
    selection: { column: 2, row: 6 },
    draft: "next",
  });
});
