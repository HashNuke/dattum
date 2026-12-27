import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  parseAddress,
  readStoredCell,
  reviewMerge,
  type ReferencePolicy,
  type StoredValue,
} from "./src/index.js";

const at = (a: string, sheetId = "s") => ({ ...parseAddress(a), sheetId });
function setup(
  values: Record<string, StoredValue> = { A1: "Keep", B1: 2 },
  formulas = true,
) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Object.entries(values).map(([a, value]) => ({
          ...parseAddress(a),
          value,
        })),
      },
      {
        id: "other",
        name: "Report",
        cells: [{ ...parseAddress("A1"), value: { formula: "Sales!B1+1" } }],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  function select(first: string, last: string) {
    p.select(parseAddress(first));
    p.extend(parseAddress(last));
  }
  select("B1", "A1");
  return {
    editor,
    p,
    select,
    read: (a: string) => readStoredCell(editor.getWorkbook().sheets[0], at(a)),
    calc: (a: string, id = "s") => p.getSnapshot().calculated!(at(a, id)),
  };
}

it("reviews exactly what is lost, validates the combined batch and restores a formula and formats together", () => {
  const { p, editor, select, read, calc } = setup({
    A1: { formula: "SUM(B1:C1)" },
    B1: 2,
    C1: { formula: "B1+1" },
    A2: "",
    B2: false,
    C2: 0,
    D2: "notes",
  });
  editor.applyFormats(0, [
    { ...at("B1"), rows: 1, columns: 1, appearance: { bold: true } },
  ]);
  select("D2", "A1");
  const notify = vi.fn();
  editor.subscribeChanges(notify);
  const original = editor.getWorkbook(),
    structure = editor.getStructureRevision();
  const validator = vi.fn((changes, _book, _format, layout) => {
    expect(changes).toHaveLength(6);
    expect(layout).toHaveLength(1);
    return [];
  });
  const off = editor.registerValidator(validator);
  expect(calc("A1")).toBe(5);
  expect(calc("A1", "other")).toBe(3);
  const review = reviewMerge(p);
  expect(review.summary).toMatchObject({
    range: "A1:D2",
    owner: "A1",
    sheetName: "Sales",
    revision: 1,
    removed: 6,
    removedFormulas: 1,
    ownerFormula: true,
    ownerBlank: false,
    clearsRedo: false,
    mayExpireUndo: false,
  });
  expect(Object.isFrozen(review.summary)).toBe(true);
  expect(editor.getWorkbook()).toBe(original);
  expect(notify).not.toHaveBeenCalled();
  expect(review.commit(true)).toBe(2);
  expect(validator).toHaveBeenCalledTimes(2);
  off();
  expect(notify).toHaveBeenCalledTimes(1);
  expect(notify.mock.calls[0][0].changes).toHaveLength(6);
  expect(notify.mock.calls[0][0].layout.value).toHaveLength(1);
  expect(editor.getStructureRevision()).toBe(structure);
  expect(editor.getWorkbook().formats).toBe(original.formats);
  expect(read("B1")).toBeUndefined();
  expect(read("A1")).toBe(original.sheets[0].blocks[0][0][0]);
  expect(calc("A1")).toBe(0);
  expect(calc("A1", "other")).toBe(1);
  expect(() => review.commit(true)).toThrow(/expired/i);
  p.undo();
  expect(editor.getWorkbook().layout ?? []).toHaveLength(0);
  expect(editor.getWorkbook().sheets).toEqual(original.sheets);
  expect(calc("A1")).toBe(5);
  expect(calc("A1", "other")).toBe(3);
  p.redo();
  expect(editor.getWorkbook().layout).toHaveLength(1);
  expect(calc("A1")).toBe(0);
  expect(editor.getStructureRevision()).toBe(structure);
  p.dispose();
});
it("keeps a blank owner empty, and unmerging alone does not recreate lost contents", () => {
  const { p, editor, read } = setup({ B1: "lost" });
  const review = reviewMerge(p);
  expect(review.summary.ownerBlank).toBe(true);
  review.commit(true);
  expect(read("A1")).toBeUndefined();
  editor.applyLayout(1, [{ kind: "unmerge", ...at("A1") }]);
  expect(read("B1")).toBeUndefined();
  p.undo();
  p.undo();
  expect(read("B1")).toBe("lost");
  p.dispose();
});
it.each([{ error: "#REF!" }, { formula: "2+2", cached: 4 }])(
  "protects stored %j in the interior but leaves a protected owner unchanged",
  (value) => {
    const { p, editor, select, read } = setup({ B1: value, C1: 2 });
    expect(() => reviewMerge(p)).toThrow(/protected|read.only/i);
    expect(editor.history().undo).toBe(0);
    select("B1", "C1");
    reviewMerge(p).commit(true);
    expect(read("B1")).toEqual(value);
    expect(read("C1")).toBeUndefined();
    p.dispose();
  },
);
it("requires the actual formula grant, a live entry session and a checked selection", () => {
  const { p, editor } = setup({ B1: { formula: "1+1" } }, false);
  expect(() => reviewMerge(p)).toThrow(/formula/i);
  expect(() => reviewMerge({ ...p })).toThrow(/unavailable/i);
  const readOnly = createWorkbookPresenter(editor);
  expect(() => reviewMerge(readOnly)).toThrow(/unavailable/i);
  readOnly.dispose();
  p.draft("new");
  expect(() => reviewMerge(p)).toThrow(/edit/i);
  p.dispose();
});
it("never reuses a refused, cancelled, superseded or stale decision", () => {
  const { p, editor, select } = setup();
  const before = editor.getWorkbook();
  const first = reviewMerge(p);
  const second = reviewMerge(p);
  expect(() => first.commit(true)).toThrow(/expired/i);
  second.cancel();
  expect(() => second.commit(true)).toThrow(/expired/i);
  const third = reviewMerge(p);
  expect(third.commit(1 as never)).toBeUndefined();
  expect(() => third.commit(true)).toThrow(/expired/i);
  const stale = reviewMerge(p);
  select("A2", "B2");
  select("B1", "A1");
  expect(() => stale.commit(true)).toThrow(/changed/i);
  const next = reviewMerge(p);
  p.activate("other");
  expect(() => next.commit(true)).toThrow(/changed/i);
  expect(editor.getWorkbook()).toBe(before);
  p.dispose();
});
it("rejects a changed revision, closure, or a validator added after review with no partial write", () => {
  const { p, editor } = setup();
  const stale = reviewMerge(p);
  editor.apply(0, [{ ...at("G2"), value: 3 }]);
  expect(() => stale.commit(true)).toThrow(/changed/i);
  const fresh = reviewMerge(p);
  const before = editor.getWorkbook(),
    history = editor.history();
  const off = editor.registerValidator(() => [
    { code: "no", field: "layout", message: "blocked" },
  ]);
  expect(() => fresh.commit(true)).toThrow(/blocked/i);
  off();
  const last = reviewMerge(p);
  editor.registerValidator(() => {
    p.dispose();
    return [];
  });
  expect(() => last.commit(true)).toThrow();
  expect(editor.getWorkbook()).toBe(before);
  expect(editor.history()).toEqual(history);
});
it("authorizes the full rectangle including blank cells for preview, execution, undo and redo", () => {
  const { p, editor, select } = setup();
  select("A1", "C2");
  let version = 1,
    deny = true;
  const policy: ReferencePolicy = {
    version: () => version,
    allow: (cell, action) =>
      !(deny && cell.row === 1 && cell.column === 2 && action === "write"),
  };
  expect(() => reviewMerge(p, policy)).toThrow(/protected/i);
  deny = false;
  const stale = reviewMerge(p, policy);
  version++;
  expect(() => stale.commit(true)).toThrow(/policy/i);
  const revoked = reviewMerge(p, policy);
  deny = true;
  expect(() => revoked.commit(true)).toThrow(/protected/i);
  deny = false;
  const hooked = reviewMerge(p, policy);
  const off = editor.registerValidator(() => {
    version++;
    return [];
  });
  expect(() => hooked.commit(true)).toThrow(/policy/i);
  off();
  reviewMerge(p, policy).commit(true);
  expect(editor.history()).toMatchObject({ undo: 1, redo: 0 });
  for (const direction of ["undo", "redo"] as const) {
    const history = editor.history();
    deny = true;
    expect(() => editor[direction]()).toThrow(/protected/i);
    expect(editor.history()).toEqual(history);
    deny = false;
    expect(editor[direction]()).toBe(true);
  }
  p.dispose();
});
it("enforces rectangle, cumulative layout and overlap limits before confirmation", () => {
  const { p, editor, select } = setup();
  p.selectRow(0);
  expect(() => reviewMerge(p)).toThrow(/rectangle/i);
  select("A1", "A1");
  expect(() => reviewMerge(p)).toThrow(/two/i);
  select("A1", "IW256");
  expect(() => reviewMerge(p)).toThrow(/256/);
  select("A1", "IV256");
  const review = reviewMerge(p);
  expect(review.summary.removed).toBe(1);
  review.commit(true);
  select("A1", "IW256");
  expect(() => reviewMerge(p)).toThrow(/256|overlap/i);
  select("A1", "A2");
  expect(() => reviewMerge(p)).toThrow(/overlap|two/i);
  select("A257", "IV512");
  expect(() => reviewMerge(p)).toThrow(/limit/i);
  expect(editor.history().undo).toBe(1);
  p.dispose();
});
