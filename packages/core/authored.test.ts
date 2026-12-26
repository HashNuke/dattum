import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  readStoredCell,
  type StoredValue,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" };
function fixture(values: StoredValue[] = []) {
  const workbook = createWorkbook([
    {
      id: "s",
      name: "Sales",
      cells: values.map((value, column) => ({ ...a, column, value })),
    },
  ]);
  const { editor, entry } = createAuthoredWorkbook({ source: "new", workbook });
  const read = (column = 0, row = 0) =>
    readStoredCell(editor.getWorkbook().sheets[0], { column, row });
  return { editor, entry, read, workbook };
}
it("keeps typed editing separate from regular scalar writes and version-one transactions", () => {
  const { editor, entry, read, workbook } = fixture(["Item"]);
  const origins: string[] = [];
  editor.subscribeChanges((change) => origins.push(change.origin));
  expect(() =>
    createAuthoredWorkbook({ source: "imported" as "new", workbook }),
  ).toThrow();
  expect(() => editor.apply(0, [{ ...a, value: 2 }])).toThrow();
  expect(
    editor.preview({
      version: 1,
      baseRevision: 0,
      transactionId: "agent",
      operations: [{ kind: "setCell", ...a, expected: "Item", value: 2 }],
    }).ok,
  ).toBe(false);
  expect(entry.apply(0, a, "2")).toBe(1);
  expect(read()).toBe(2);
  expect(() => entry.apply(0, a, "3")).toThrow(/stale/i);
  entry.apply(1, a, "true");
  expect(read()).toBe(true);
  entry.apply(2, a, "'12");
  expect(read()).toBe("12");
  expect(origins).toEqual(["entry", "entry", "entry"]);
  const off = editor.registerValidator((changes) =>
    typeof changes[0].value === "boolean"
      ? [{ field: "value", message: "blocked", code: "policy" }]
      : [],
  );
  expect(() => editor.undo()).toThrow(/blocked/i);
  expect(read()).toBe("12");
  expect(editor.history().undo).toBe(3);
  off();
  editor.undo();
  expect(read()).toBe(true);
  editor.redo();
  expect(read()).toBe("12");
});
it("does not bypass read-only cells, table types, hidden cells or registered rules", () => {
  const { editor, entry, read } = fixture([
    "Value",
    { formula: "1+2" },
    { error: "#REF!" },
  ]);
  for (const column of [1, 2])
    expect(() => entry.apply(0, { ...a, column }, "27")).toThrow(/read.only/i);
  entry.apply(0, { ...a, row: 1 }, "2");
  editor.defineTable(1, { name: "Data", ...a, rows: 2, columns: 1 });
  expect(() => entry.apply(2, a, "other")).toThrow();
  expect(() => entry.apply(2, { ...a, row: 1 }, "oops")).toThrow();
  expect(read(0, 1)).toBe(2);
  editor.applyLayout(2, [{ kind: "merge", ...a, row: 3, rows: 1, columns: 2 }]);
  expect(() => entry.apply(3, { ...a, row: 3, column: 1 }, "1")).toThrow();
  editor.registerValidator(() => [
    { code: "policy", field: "value", message: "locked" },
  ]);
  expect(() => entry.apply(3, { ...a, row: 3 }, "1")).toThrow(/locked/);
  expect(read(0, 3)).toBeUndefined();
});
it("parses a bounded paste as scalars only, with private handles and revalidation", () => {
  const { editor, entry, read } = fixture([2, "Old"]);
  const preview = (text: string, transactionId = "paste") =>
    entry.previewPaste({
      sheetId: "s",
      anchor: a,
      extent: a,
      transactionId,
      text,
    });
  expect(preview("a\t2\n3").ok).toBe(false);
  expect(preview("1\t".repeat(10000)).ok).toBe(false);
  const review = preview("007\t3\tfalse\t=1+2\t'13");
  if (!review.ok) throw Error(review.error.message);
  expect(review.changes.map((c) => c.value)).toEqual([
    "007",
    3,
    false,
    "=1+2",
    "13",
  ]);
  expect(read()).toBe(2);
  expect(() => editor.commit(review.previewId)).toThrow();
  const off = editor.registerValidator(() => [
    { code: "policy", field: "value", message: "blocked" },
  ]);
  expect(() => entry.commit(review.previewId)).toThrow();
  expect(read()).toBe(2);
  off();
  const receipt = entry.commit(review.previewId);
  expect(entry.commit(review.previewId)).toBe(receipt);
  expect([read(), read(1), read(2), read(3), read(4)]).toEqual([
    "007",
    3,
    false,
    "=1+2",
    "13",
  ]);
  editor.undo();
  expect(read()).toBe(2);
  const cancelled = preview("4", "new");
  if (!cancelled.ok) throw Error();
  entry.cancelPreview(cancelled.previewId);
  expect(() => entry.commit(cancelled.previewId)).toThrow();
});
it("refuses a capability from a different workbook before subscribing", () => {
  const { editor } = fixture(),
    other = fixture();
  expect(() =>
    createWorkbookPresenter(editor, { entry: other.entry }),
  ).toThrow();
  expect(() =>
    createWorkbookPresenter(editor, { entry: { ...other.entry, editor } }),
  ).toThrow();
});
it("opts a presenter into typed entry while keeping other views on their existing policy", () => {
  const { editor, entry, read } = fixture();
  const typed = createWorkbookPresenter(editor, { entry }),
    ordinary = createWorkbookPresenter(editor);
  typed.draft("0.125");
  expect(typed.commit()).toBe(true);
  expect(read()).toBe(0.125);
  expect(typed.getSnapshot().draft).toBe("0.125");
  ordinary.draft("Tea");
  expect(ordinary.commit()).toBe(false);
  ordinary.cancel();
  typed.draft("'450");
  expect(typed.commit()).toBe(true);
  expect(read()).toBe("450");
  expect(typed.getSnapshot().draft).toBe("'450");
  typed.draft(typed.getSnapshot().draft);
  expect(typed.commit()).toBe(true);
  expect(editor.getChangeRevision()).toBe(2);
  typed.draft("TRUE");
  editor.apply(2, [{ ...a, column: 3, value: "external" }]);
  expect(typed.commit()).toBe(false);
  expect(typed.getSnapshot()).toMatchObject({
    draft: "TRUE",
    mode: "edit",
    error: expect.stringMatching(/stale/i),
  });
  typed.cancel();
  typed.draft("");
  expect(typed.commit()).toBe(true);
  expect(read()).toBeUndefined();
  expect(typed.previewPaste("5\tFALSE\t=2+2")).toBe(true);
  expect(typed.getSnapshot().paste?.map((c) => c.value)).toEqual([
    5,
    false,
    "=2+2",
  ]);
  typed.cancel();
  expect(read()).toBeUndefined();
  expect(typed.previewPaste("5\tFALSE\t=2+2")).toBe(true);
  expect(typed.confirmPaste()).toBe(true);
  expect(read(1)).toBe(false);
  expect(read(2)).toBe("=2+2");
  typed.select({ ...a, column: 2 });
  expect(typed.getSnapshot().draft).toBe("'=2+2");
  typed.undo();
  expect(read(1)).toBeUndefined();
  typed.dispose();
  ordinary.dispose();
});
it("keeps literal clipboard contents and typed values safe through stale paste, retry and undo", () => {
  const { editor, entry, read } = fixture([2, { formula: "1+2" }]);
  const p = createWorkbookPresenter(editor, { entry });
  expect(p.previewPaste("false\t5")).toBe(false);
  expect(p.previewPaste("'=42")).toBe(true);
  editor.apply(0, [{ ...a, value: 7 }]);
  expect(p.confirmPaste()).toBe(false);
  expect(read()).toBe(7);
  expect(p.previewPaste("=42")).toBe(true);
  expect(p.confirmPaste()).toBe(true);
  expect(read()).toBe("=42");
  p.undo();
  expect(read()).toBe(7);
  p.dispose();
});
it("uses the effective percentage code only on direct entry and keeps General raw", () => {
  const { editor, entry, read } = fixture();
  const input = (column: number, text: string) =>
    entry.apply(editor.getChangeRevision(), { ...a, column }, text);
  const code = "0.0%" as const;
  input(0, "0.125");
  input(1, "10");
  editor.applyFormats(2, [{ ...a, column: 1, columns: 11, rows: 1, code }]);
  [
    "0.125",
    "10",
    "0.1",
    "-10",
    "1",
    "12.5%",
    "007",
    "'10",
    "0.1%",
    "1e-307%",
  ].forEach((text, i) => input(i + 2, text));
  expect(Array.from({ length: 12 }, (_, i) => read(i))).toEqual([
    0.125,
    10,
    0.125,
    0.1,
    0.1,
    -0.1,
    0.01,
    0.125,
    "007",
    "10",
    0.001,
    "1e-307%",
  ]);
  const p = createWorkbookPresenter(editor, { entry });
  const cells = p.project(1, 12).rows[0].cells;
  expect(cells.slice(0, 5).map((c) => c.text)).toEqual([
    "0.125",
    "1000.0%",
    "12.5%",
    "10.0%",
    "10.0%",
  ]);
  p.select({ ...a, column: 1 });
  expect(p.getSnapshot().draft).toBe("10");
  input(1, "1.5");
  input(1, "1.6");
  expect(read(1)).toBe(1.6);
  input(1, "1.6");
  expect(read(1)).toBe(1.6);
  input(1, "");
  expect(p.previewPaste("10\t12.5%")).toBe(true);
  expect(p.confirmPaste()).toBe(true);
  expect(read(1)).toBe(10);
  expect(read(2)).toBe("12.5%");
  p.select({ ...a, column: 2 });
  p.draft(p.getSnapshot().draft);
  expect(p.commit()).toBe(true);
  expect(read(2)).toBe("12.5%");
  input(0, "12.5%");
  expect(read()).toBe("12.5%");
  p.dispose();
});
