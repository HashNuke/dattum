import { it, expect } from "vitest";
import { createDataGrid, createRecordPresenter } from "./src/index.js";
function setup() {
  const grid = createDataGrid({
    strict: true,
    columns: [
      { type: "number", title: "Stock", field: "stock", min: 0 },
      { type: "boolean", title: "Live", field: "live", nullable: true },
      { type: "date", title: "Date", field: "date", nullable: true },
      {
        type: "singleSelect",
        field: "status",
        title: "Status",
        options: [
          { id: "s", label: "Sent" },
          { id: "b", label: "Backlog" },
        ],
      },
      { type: "text", field: "text", title: "Text" },
    ],
    rows: [
      { id: "a", stock: 10, live: false, status: "s", text: "A" },
      { id: "b", stock: 2, live: null, status: "b", text: "B" },
    ],
  });
  return { grid, p: createRecordPresenter(grid) };
}
it("keeps rejected drafts pinned through a sort, honors stale revisions and supports cancellation", () => {
  const { grid, p } = setup();
  p.input("12 units");
  expect(p.commit()).toBe(false);
  expect(p.getSnapshot()).toMatchObject({
    draft: "12 units",
    error: { id: "a", field: "stock", expected: "number" },
  });
  p.input("-1");
  expect(p.commit()).toBe(false);
  p.input("12");
  grid.sort("stock");
  expect(p.commit()).toBe(true);
  expect(grid.getField({ id: "a", field: "stock" })).toBe(12);
  p.input("4");
  grid.setField({ id: "b", field: "stock", value: 5 });
  expect(p.commit()).toBe(false);
  expect(p.getSnapshot().error.code).toBe("stale");
  p.cancel();
  expect(p.getSnapshot().draft).toBeUndefined();
  expect(p.clear()).toBe(false);
  expect(p.getSnapshot().error.code).toBe("required");
  p.dispose();
  expect(() => p.input("4")).toThrow();
});
it("separates nulls and explicit empty text, exposing the right editor and option IDs", () => {
  const { grid, p } = setup();
  p.select({ id: "a", field: "live" });
  expect(p.getSnapshot().column.type).toBe("boolean");
  expect(p.clear()).toBe(true);
  expect(grid.getField({ id: "a", field: "live" })).toBeNull();
  p.select({ id: "a", field: "status" });
  expect(p.choose("b")).toBe(true);
  expect(p.getSnapshot()).toMatchObject({ value: "b", display: "Backlog" });
  p.select({ id: "b", field: "text" });
  p.input("");
  expect(p.commit()).toBe(true);
  expect(p.getSnapshot().value).toBe("");
  p.dispose();
});
it("pastes by sorted record identity, reports the failing field and rolls back once", () => {
  const { grid, p } = setup();
  grid.sort("stock");
  p.select({ id: "b", field: "stock" });
  expect(p.paste("7\tTRUE\n8\tinvalid")).toBe(false);
  expect(p.getSnapshot().error).toMatchObject({
    id: "a",
    field: "live",
    operationIndex: 3,
  });
  expect(grid.getState().revision).toBe(0);
  expect(p.paste("7\tTRUE\n8\t")).toBe(true);
  expect(grid.getField({ id: "a", field: "live" })).toBeNull();
  expect(grid.getField({ id: "b", field: "stock" })).toBe(7);
  grid.undo();
  expect(grid.getState().rows.map((r) => r.stock)).toEqual([2, 10]);
  expect(p.paste("1\n2\n3")).toBe(false);
  p.dispose();
});
it("bounds the visible projection around the selected record", () => {
  const grid = createDataGrid({
    strict: true,
    columns: [{ field: "x", type: "number", title: "X" }],
    rows: Array.from({ length: 200 }, (_, i) => ({ id: String(i), x: i })),
  });
  const p = createRecordPresenter(grid);
  p.select({ id: "150", field: "x" });
  const view = p.project();
  expect(view.rows.length).toBeLessThanOrEqual(20);
  expect(view.rows.at(-1)?.cells[0]).toMatchObject({
    text: "150",
    selected: true,
  });
  p.dispose();
});
