import { it, expect, vi } from "vitest";
import {
  createDataGrid,
  SET_FIELD_COMMAND,
  SET_TYPED_FIELD_COMMAND,
  SORT_COMMAND,
} from "./src/index.js";
const config = {
  strict: true,
  columns: [
    { field: "stock", title: "Stock", type: "number", min: 0, nullable: true },
    { field: "sku", title: "SKU", type: "text" },
  ],
  rows: [
    { id: "p", stock: 10, sku: "x" },
    { id: "q", stock: 2, sku: "y" },
    { id: "r", stock: null, sku: "z" },
  ],
} as const;
const target = { id: "p", field: "stock" } as const;
it("orders numbers with null last and pins typed writes to stable IDs after sorting", () => {
  const g = createDataGrid(config);
  g.dispatchCommand(SORT_COMMAND, { field: "stock", descending: false });
  const ids = () => g.getState().rows.map((r) => r.id);
  expect(ids()).toEqual(["q", "p", "r"]);
  expect(g.dispatchCommand(SET_FIELD_COMMAND, { ...target, value: "1" })).toBe(
    false,
  );
  expect(g.getField(target)).toBe(10);
  expect(
    g.dispatchCommand(SET_TYPED_FIELD_COMMAND, { ...target, value: 1 }),
  ).toBe(true);
  expect(ids()).toEqual(["p", "q", "r"]);
  expect(g.getState().revision).toBe(1);
  g.sort("stock", true);
  expect(ids()).toEqual(["q", "p", "r"]);
  expect(g.undo()).toBe(true);
  expect(ids()).toEqual(["p", "q", "r"]);
  expect(g.getField(target)).toBe(10);
  expect(g.redo()).toBe(true);
  expect(g.getField(target)).toBe(1);
  expect(() => g.getField({ ...target, id: "missing" })).toThrow();
});
it("validates complete batches before publishing and rejects stale writes and duplicate targets", () => {
  const g = createDataGrid(config),
    notify = vi.fn();
  g.subscribe(notify);
  const write = { ...target, value: 0 };
  for (const [code, op] of [
    ["range", { ...write, id: "q", value: -1 }],
    ["type", { ...write, id: "q", value: "2" }],
    ["duplicate", write],
    ["unknownField", { ...write, field: "id" }],
    ["unknownRecord", { ...write, id: "absent" }],
  ] as const) {
    expect(g.apply(0, [write, op])).toMatchObject({
      ok: false,
      error: { code, operationIndex: 1 },
    });
  }
  expect(g.getState().revision).toBe(0);
  expect(notify).not.toHaveBeenCalled();
  expect(g.apply(0, [write, { ...write, id: "q" }])).toMatchObject({
    ok: true,
    revision: 1,
    affected: [target, { ...target, id: "q" }],
  });
  expect(g.apply(0, [write])).toMatchObject({
    ok: false,
    error: { code: "stale" },
  });
  expect(g.setField(write)).toMatchObject({
    ok: true,
    revision: 1,
    affected: [],
  });
  expect(notify).toHaveBeenCalledOnce();
  g.undo();
  expect(g.getField(target)).toBe(10);
  expect(g.getField({ ...target, id: "q" })).toBe(2);
});
it("refuses invalid initial data with structured diagnostics and retains legacy behavior", () => {
  try {
    createDataGrid({ ...config, rows: [{ id: "p", stock: -1, sku: "0" }] });
    throw Error();
  } catch (e) {
    expect(e).toMatchObject({
      issue: { code: "range", field: "stock", id: "p" },
    });
  }
  const legacy = createDataGrid({
    columns: [{ field: "sku", title: "sku" }],
    rows: [{ id: "p", sku: "0012" }],
  });
  expect(legacy.getState().data.kind).toBe("table");
});
