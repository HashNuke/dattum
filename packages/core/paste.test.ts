import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  previewPaste,
  parseAddress,
  storedCells,
  type TransactionPreview,
} from "./src/index.js";
function setup() {
  const workbook = createWorkbook([
    {
      id: "s",
      name: "Inventory",
      cells: [
        { row: 1, column: 1, value: 8 },
        { row: 1, column: 2, value: true },
        { row: 2, column: 1, value: "existing" },
        { row: 3, column: 2, value: { formula: "B2", cached: 8 } },
        { row: 3, column: 1, value: { error: "#N/A" } },
      ],
    },
  ]);
  const editor = createSpreadsheet({ workbook });
  function paste(text: string, anchor = "B2", end = anchor) {
    return previewPaste(editor, {
      sheetId: "s",
      anchor: parseAddress(anchor),
      extent: parseAddress(end),
      text,
      transactionId: "paste",
    });
  }
  return { workbook, editor, paste };
}
function valid(p: TransactionPreview) {
  if (!p.ok) throw Error(p.error.message);
  return p;
}
it("pastes plain TSV into reversed rectangles in a single undoable edit", () => {
  const { workbook, editor, paste } = setup();
  const preview = valid(paste("12\tFALSE\r\n\t=1+1\r\n", "C3", "B2"));
  expect(editor.getWorkbook()).toBe(workbook);
  expect(preview.changes.map((c) => c.value)).toEqual([
    12,
    false,
    undefined,
    "=1+1",
  ]);
  editor.commit(preview.previewId);
  const changed = editor.getWorkbook();
  expect([...storedCells(changed.sheets[0])].map((c) => c.value)).toEqual([
    12,
    false,
    "=1+1",
    { error: "#N/A" },
    { formula: "B2", cached: 8 },
  ]);
  editor.undo();
  expect(editor.getWorkbook().sheets).toEqual(workbook.sheets);
  editor.redo();
  expect(editor.getWorkbook().sheets).toEqual(changed.sheets);
});
it("expands from one cell, treating quotes literally and clearing trailing fields", () => {
  const { paste } = setup();
  expect(
    valid(paste('"hello"\t2\t\n', "A1")).changes.map((c) => c.value),
  ).toEqual(['"hello"', "2"]);
});
it("rejects malformed, oversized, mismatched, protected and mistyped destinations before publication", () => {
  const { editor, paste, workbook } = setup();
  for (const args of [
    ["1\t2\n3"],
    ["1\r2"],
    ["1\n2", "XFD1048576"],
    ["x\ty", "XFD1"],
    ["1", "B2", "C3"],
    ["1\tXXX"],
    ["ok\nx", "C3"],
    ["ok\nx", "B3"],
    ["😀".repeat(262145)],
    ["\t".repeat(10000)],
  ])
    expect(paste(args[0], args[1], args[2])).toMatchObject({ ok: false });
  expect(editor.getWorkbook()).toBe(workbook);
  expect(editor.canUndo()).toBe(false);
});
it("accepts exactly 10000 cells and one MiB of UTF-8 input", () => {
  const { editor, paste } = setup();
  const large = valid(paste(("1\t".repeat(9) + "1\n").repeat(1000), "D1"));
  expect(large.changes.length).toBe(10000);
  editor.cancelPreview(large.previewId);
  const exact = valid(paste("😀".repeat(262144), "A1"));
  expect(exact.changes).toHaveLength(1);
});
it("bounds both dimensions before parsing, including a ragged final line and mixed UTF-8 widths", () => {
  const { paste } = setup();
  for (const text of [
    "\n".repeat(10001),
    "a\tb\nc",
    "a\tb\n" + "\t".repeat(9998),
  ])
    expect(paste(text, "A1").ok).toBe(false);
  const exact = "🧪".repeat(262142) + "€éabc";
  expect(paste(exact + "x", "A1").ok).toBe(false);
  expect(paste(exact, "A1").ok).toBe(true);
});
