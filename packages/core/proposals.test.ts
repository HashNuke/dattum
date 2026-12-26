import { it, expect, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  readStoredCell,
  type TransactionRequest,
} from "./src/index.js";
function setup() {
  const workbook = createWorkbook([
    {
      id: "s",
      name: "Inventory",
      cells: [
        { row: 0, column: 0, value: 1 },
        { row: 0, column: 1, value: { formula: "A1", cached: 1 } },
      ],
    },
  ]);
  const editor = createSpreadsheet({ workbook });
  const op = {
    kind: "setCell",
    sheetId: "s",
    row: 0,
    column: 0,
    expected: 1,
    value: 2,
  } as const;
  const request: TransactionRequest = {
    version: 1,
    transactionId: "test",
    baseRevision: 0,
    operations: [op],
  };
  return { editor, op, request };
}
it("freezes an exact preview and deduplicates accepted intent after undo", () => {
  const { editor, request, op } = setup();
  const notify = vi.fn();
  editor.subscribe(notify);
  const input = { ...op, value: 2 };
  const preview = editor.preview({ ...request, operations: [input] });
  expect(preview.ok).toBe(true);
  if (!preview.ok) throw Error();
  expect(preview.changes).toMatchObject([{ previous: 1, value: 2 }]);
  expect(Object.isFrozen(preview.changes[0])).toBe(true);
  input.value = 7;
  expect(notify).not.toHaveBeenCalled();
  const receipt = editor.commit(preview.previewId);
  expect(receipt).toMatchObject({
    revision: 1,
    transactionId: "test",
    affected: [{ sheetId: "s", column: 0, row: 0 }],
  });
  expect(readStoredCell(editor.getWorkbook().sheets[0], op)).toBe(2);
  expect(editor.commit(preview.previewId)).toBe(receipt);
  editor.undo();
  const duplicate = editor.preview(request);
  if (!duplicate.ok) throw Error();
  expect(editor.commit(duplicate.previewId)).toBe(receipt);
  expect(editor.preview({ ...request, operations: [input] })).toMatchObject({
    ok: false,
    error: { code: "conflict" },
  });
  expect(notify).toHaveBeenCalledTimes(2);
});
it("reports operation diagnostics without retaining invalid requests", () => {
  const { editor, op, request } = setup();
  for (const [code, patch] of [
    ["readOnly", { column: 1 }],
    ["bounds", { row: -1 }],
    ["type", { value: "bad" }],
    ["expected", { expected: 2 }],
    ["duplicate", {}],
  ] as const) {
    expect(
      editor.preview({
        ...request,
        operations: [
          { ...op, row: 3, expected: undefined },
          {
            ...op,
            ...(code === "duplicate" ? { row: 3, expected: undefined } : patch),
          },
        ],
      }),
    ).toMatchObject({ ok: false, error: { code, operationIndex: 1 } });
  }
  expect(
    editor.preview({ ...request, operations: Array(10001).fill(op) }),
  ).toMatchObject({ ok: false, error: { code: "tooLarge" } });
  expect(editor.getWorkbook().revision).toBe(0);
});
it("expires cancelled, evicted, foreign and stale proposals without mutating state", () => {
  const { editor, op, request } = setup();
  function id(n: number) {
    const p = editor.preview({ ...request, transactionId: String(n) });
    if (!p.ok) throw Error();
    return p.previewId;
  }
  const token = id(0);
  for (let i = 1; i <= 16; i++) id(i);
  expect(() => editor.commit(token)).toThrow();
  const cancel = id(17);
  editor.cancelPreview(cancel);
  expect(() => editor.commit(cancel)).toThrow();
  const stale = id(18);
  expect(() => setup().editor.commit(stale)).toThrow();
  editor.apply(0, [op]);
  expect(() => editor.commit(stale)).toThrow(/Stale/);
  expect(editor.getWorkbook().revision).toBe(1);
});
it("identifies a bad expected value and isolates observer failures after acceptance", () => {
  const { editor, op, request } = setup();
  expect(
    editor.preview({ ...request, operations: [{ ...op, expected: NaN }] }),
  ).toMatchObject({ ok: false, error: { field: "expected" } });
  const notify = vi.fn();
  const log = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    editor.subscribe(() => {
      throw Error("observer");
    });
    editor.subscribe(notify);
    const p = editor.preview(request);
    if (!p.ok) throw Error();
    expect(editor.commit(p.previewId).revision).toBe(1);
    expect(notify).toHaveBeenCalledOnce();
    expect(log).toHaveBeenCalledOnce();
  } finally {
    log.mockRestore();
  }
});
it("evicts old receipts when repeated accepted requests reach the text budget", () => {
  const { editor, op, request } = setup();
  const value = "a".repeat(1024 * 1024);
  editor.apply(0, [{ sheetId: "s", column: 0, row: 3, value }]);
  let first = Symbol();
  for (let i = 0; i < 5; i++) {
    const p = editor.preview({
      ...request,
      transactionId: String(i),
      baseRevision: 1,
      operations: [{ ...op, row: 3, value, expected: value }],
    });
    if (!p.ok) throw Error(p.error.message);
    if (!i) first = p.previewId;
    editor.commit(p.previewId);
  }
  expect(() => editor.commit(first)).toThrow(/expired/);
});
