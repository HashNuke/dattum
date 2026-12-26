import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createCalculation,
  readStoredCell,
  copySelection,
  registerCopyPolicy,
  type StoredValue,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" },
  b = { ...a, column: 1 },
  c = { ...a, column: 2 };
function setup(values: StoredValue[] = []) {
  const workbook = createWorkbook([
    {
      id: "s",
      name: "Sales",
      cells: values.map((value, column) => ({ ...a, column, value })),
    },
  ]);
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook,
    formulas: true,
  });
  const p = createWorkbookPresenter(editor, { entry });
  const read = (column = 0) =>
    readStoredCell(editor.getWorkbook().sheets[0], { row: 0, column });
  const shown = () => p.project(2, 5).rows[0].cells.map((cell) => cell.text);
  return { editor, entry, p, read, shown, workbook };
}
it("binds formula entry to the exact authored editor and owns one calculation per presenter", () => {
  const { editor, entry, p, workbook } = setup([1, { formula: "A1+1" }]);
  expect(p.getSnapshot().canEditFormulas).toBe(true);
  const alt = createWorkbookPresenter(editor, { entry });
  const ordinary = createWorkbookPresenter(editor);
  const live = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  ordinary.select(b);
  live.select(b);
  expect(ordinary.getSnapshot().readOnly).toBe(true);
  expect(live.getSnapshot().readOnly).toBe(true);
  const foreign = createAuthoredWorkbook({ source: "new", workbook });
  expect(() => createWorkbookPresenter(foreign.editor, { entry })).toThrow(
    /different/,
  );
  expect(() =>
    createWorkbookPresenter(editor, { entry: { ...entry } }),
  ).toThrow(/different/);
  const calc = vi.fn(createCalculation);
  expect(() =>
    createWorkbookPresenter(editor, { entry, calculate: calc }),
  ).toThrow(/calculation/i);
  expect(calc).not.toHaveBeenCalled();
  expect(() =>
    createAuthoredWorkbook({
      source: "new",
      workbook,
      formulas: "false" as unknown as true,
    }),
  ).toThrow();
  p.dispose();
  alt.select(b);
  expect(alt.getSnapshot()).toMatchObject({
    readOnly: false,
    formulaDraft: true,
    draft: "=A1+1",
  });
  alt.draft("=A1*3", "formula");
  expect(alt.commit()).toBe(true);
  expect(alt.getSnapshot().calculated!(b)).toBe(3);
  expect(live.getSnapshot().calculated!(b)).toBe(3);
  expect(() => p.draft("=11", "formula")).toThrow(/disposed/);
  alt.dispose();
  ordinary.dispose();
  live.dispose();
});
it("replaces a formula, a scalar or a blank atomically and updates downstream calculations and history", () => {
  const { p, editor, entry, read, shown } = setup([
    2,
    { formula: "A1+1" },
    { formula: "B1+1" },
  ]);
  const events: string[] = [];
  editor.subscribeChanges((change) => events.push(change.origin));
  p.select(b);
  p.draft("=A1+1", "formula");
  expect(p.commit()).toBe(true);
  expect(editor.canUndo()).toBe(false);
  p.draft("=A1*4", "formula");
  expect(p.commit()).toBe(true);
  expect(shown().slice(0, 3)).toEqual(["2", "8", "9"]);
  p.draft("12");
  expect(p.commit()).toBe(true);
  expect(read(1)).toBe(12);
  expect(shown()[2]).toBe("13");
  expect(editor.history().undo).toBe(2);
  p.undo();
  expect(shown()[2]).toBe("9");
  p.redo();
  expect(shown()[2]).toBe("13");
  entry.applyFormula(4, b, "A1+2");
  p.draft("");
  expect(p.commit()).toBe(true);
  expect(read(1)).toBeUndefined();
  expect(shown()[2]).toBe("1");
  p.undo();
  expect(shown()[2]).toBe("5");
  expect(events).toEqual([
    "formula-entry",
    "formula-entry",
    "undo",
    "redo",
    "formula-entry",
    "formula-entry",
    "undo",
  ]);
  p.dispose();
});
it("retains drafts on grammar, policy and revision errors and leaves live errors editable", () => {
  const { p, editor, read, shown } = setup([1]);
  for (const text of [
    "=",
    "=SUM(",
    "=WEBSERVICE(A1)",
    "=" + "1".repeat(8193),
  ]) {
    p.draft(text, "formula");
    expect(p.commit()).toBe(false);
    expect(p.getSnapshot()).toMatchObject({
      mode: "edit",
      draft: text,
      formulaDraft: true,
      error: expect.stringMatching(/formula/i),
    });
    expect(read()).toBe(1);
  }
  p.draft("=1/0", "formula");
  const off = editor.registerValidator((changes) =>
    typeof changes[0]?.value === "object"
      ? [{ code: "policy", field: "value", message: "blocked" }]
      : [],
  );
  expect(p.commit()).toBe(false);
  expect(p.getSnapshot().error).toMatch(/blocked/);
  off();
  expect(p.commit()).toBe(true);
  expect(shown()[0]).toBe("#DIV/0!");
  p.draft("=B1", "formula");
  editor.apply(1, [{ ...c, value: 1 }]);
  expect(p.commit()).toBe(false);
  expect(p.getSnapshot()).toMatchObject({
    draft: "=B1",
    error: expect.stringMatching(/stale/i),
  });
  p.cancel();
  p.draft("=A1", "formula");
  expect(p.commit()).toBe(true);
  expect(shown()[0]).toBe("#CYCLE!");
  p.undo();
  expect(shown()[0]).toBe("#DIV/0!");
  p.draft("4");
  expect(p.commit()).toBe(true);
  expect(shown()[0]).toBe("4");
  p.dispose();
});
it("requires explicit formula intent, keeps escaped and pasted text literal and respects copy permission", () => {
  const { editor, p, read, entry } = setup(["=1+2", { formula: "1+2" }]);
  expect(p.getSnapshot()).toMatchObject({
    draft: "'=1+2",
    formulaDraft: false,
  });
  p.draft(p.getSnapshot().draft);
  expect(p.commit()).toBe(true);
  expect(read()).toBe("=1+2");
  p.draft("=2+2");
  expect(p.commit()).toBe(true);
  expect(read()).toBe("=2+2");
  p.select(b);
  expect(p.previewPaste("5")).toBe(false);
  expect(() =>
    editor.apply(editor.getChangeRevision(), [{ ...b, value: "changed" }]),
  ).toThrow();
  expect(copySelection(p).text).toBe("3");
  expect(() => copySelection(p, { formulas: true })).toThrow();
  const off = registerCopyPolicy(p, () => true);
  expect(copySelection(p, { formulas: true, safe: false }).text).toBe("=1+2");
  off();
  p.draft("'=4+4");
  expect(p.commit()).toBe(true);
  expect(read(1)).toBe("=4+4");
  p.select(c);
  expect(p.previewPaste("=SUM(A1:A2)")).toBe(true);
  expect(p.confirmPaste()).toBe(true);
  expect(read(2)).toBe("=SUM(A1:A2)");
  expect(() =>
    entry.applyFormula(editor.getChangeRevision(), c, "UNSUPPORTED(1)"),
  ).toThrow();
  p.dispose();
});
it("protects cached source, errors, tables, validator rules and percent inputs", () => {
  const { p, read, entry, editor, shown } = setup([
    { error: "#N/A" },
    { formula: "1+2", cached: 3 },
    0.125,
  ]);
  expect(p.getSnapshot().readOnly).toBe(true);
  expect(() => entry.applyFormula(0, a, "3")).toThrow();
  p.select(b);
  expect(p.getSnapshot().readOnly).toBe(true);
  expect(() => entry.apply(0, b, "2")).toThrow();
  expect(() => entry.applyFormula(0, b, "4")).toThrow();
  p.select(c);
  editor.applyFormats(0, [{ ...c, rows: 1, columns: 1, code: "0.0%" }]);
  p.draft("=10", "formula");
  expect(p.commit()).toBe(true);
  expect(shown()[2]).toBe("1000.0%");
  const fail = editor.registerValidator(() => [
    { code: "policy", field: "value", message: "blocked" },
  ]);
  p.draft("8");
  expect(p.commit()).toBe(false);
  expect(read(2)).toEqual({ formula: "10" });
  fail();
  expect(p.commit()).toBe(true);
  expect(read(2)).toBe(8);
  p.dispose();
  const doc = setup(["Units", "Price"]);
  doc.editor.apply(0, [
    { ...a, row: 1, value: 2 },
    { ...b, row: 1, value: 4 },
  ]);
  doc.editor.defineTable(1, { name: "SalesData", ...a, rows: 2, columns: 2 });
  expect(() => doc.entry.applyFormula(2, { ...a, row: 1 }, "2+2")).toThrow(
    /table/i,
  );
  expect(doc.editor.getChangeRevision()).toBe(2);
  doc.p.dispose();
});
it("keeps a calculated table field read-only in the presenter", () => {
  const { p, editor } = setup(["Units", "Price", "Amount"]);
  editor.apply(0, [
    { ...a, row: 1, value: 2 },
    { ...b, row: 1, value: 3 },
  ]);
  editor.defineTable(1, {
    name: "Items",
    ...a,
    rows: 2,
    columns: 3,
    product: { left: "Units", right: "Price", field: "Amount" },
  });
  p.select({ ...c, row: 1 });
  expect(p.getSnapshot()).toMatchObject({
    readOnly: true,
    formulaDraft: false,
    draft: "=A2*B2",
  });
  expect(p.project(2, 3).actions.edit).toBe(false);
  p.draft("9");
  expect(p.commit()).toBe(false);
  expect(p.getSnapshot().calculated!({ ...c, row: 1 })).toBe(6);
  p.dispose();
});
it("cannot redirect a rejected draft from A1 to B1 during validation", () => {
  const { p, editor, read } = setup();
  p.draft("=1+2", "formula");
  const remove = editor.registerValidator(() => {
    p.select(b);
    return [{ code: "policy", field: "value", message: "blocked" }];
  });
  expect(p.commit()).toBe(false);
  expect(p.getSnapshot()).toMatchObject({
    selection: { column: 0, row: 0 },
    draft: "=1+2",
    mode: "edit",
  });
  remove();
  expect(p.commit()).toBe(true);
  expect(read()).toEqual({ formula: "1+2" });
  expect(read(1)).toBeUndefined();
  p.dispose();
});

it("tracks coalesced field edits, intent-only undo and recovery after a rejected formula", () => {
  const { p, editor } = setup();
  const plain = createWorkbookPresenter(editor);
  expect(plain.createFormulaInput).toBeUndefined();
  const input = p.createFormulaInput!();
  input.select(0);
  input.change("=2+2", 4, "insertFromPaste");
  expect(p.getSnapshot().formulaDraft).toBe(false);
  input.select(0);
  input.change("=2+2", 1, "insertText", "=");
  expect(p.getSnapshot().formulaDraft).toBe(true);
  input.change("=2+2", 4, "historyUndo");
  expect(p.getSnapshot().formulaDraft).toBe(false);
  input.change("=2+2", 4, "historyRedo");
  expect(p.getSnapshot().formulaDraft).toBe(true);
  input.select(4);
  input.change("=2+2+", 5, "insertText", "+");
  input.select(5);
  input.change("=2+2+(", 6, "insertText", "(");
  expect(p.commit()).toBe(false);
  input.change("=2+2", 4, "historyUndo");
  expect(p.getSnapshot().formulaDraft).toBe(true);
  expect(p.commit()).toBe(true);
  p.select(b);
  input.change("=2+2", 4, "historyUndo");
  expect(p.getSnapshot().formulaDraft).toBe(false);
  p.cancel();
  p.dispose();
  expect(() => input.change("=1", 2, "insertText", "1")).toThrow(/disposed/);
  plain.dispose();
});
