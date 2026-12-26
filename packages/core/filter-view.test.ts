import { it, expect, vi } from "vitest";
import { createFilterView } from "./src/index.js";
function fixture() {
  const rows = [
    { id: "a", values: ["Tea", 5] },
    { id: "b", values: ["Cake", 1] },
    { id: "c", values: ["tea", 3] },
  ];
  let refresh = () => {};
  const read = vi.fn(() => rows);
  const view = createFilterView({
    fields: [
      { field: "Name", type: "text" },
      { field: "Qty", type: "number" },
    ],
    read,
    subscribe(fn) {
      refresh = fn;
      return () => {};
    },
    write(id, field, value) {
      rows.find((r) => r.id === id)!.values[field === "Name" ? 0 : 1] =
        value as string | number;
      refresh();
    },
  });
  return { view, read, refresh };
}
it("filters typed values before sorting and copies just visible IDs", () => {
  const { view, read } = fixture();
  view.filter({ field: "Name", op: "contains", value: "TE" });
  view.filter({ field: "Qty", op: "gt", value: 2 });
  view.select({ row: 1, column: 1 }, true);
  expect(view.copy()).toBe("Tea\t5\r\ntea\t3");
  view.sort("Qty");
  expect(view.copy()).toBe("tea\t3\r\nTea\t5");
  expect(view.getSnapshot().band?.anchor.row).toBe(1);
  expect(read).toHaveBeenCalledTimes(1);
  expect(() => view.filter({ field: "Name", op: "gt", value: 2 })).toThrow();
  expect(view.getSnapshot().rows).toHaveLength(2);
});
it("targets the visible row, blocks filters during drafts and recovers after hidden and stale edits", () => {
  const { view, refresh } = fixture();
  view.filter({ field: "Qty", op: "gt", value: 2 });
  view.select({ row: 0, column: 1 });
  view.begin();
  expect(() => view.clear()).toThrow();
  view.commit("1");
  expect(view.getSnapshot().rows.map((r) => r.id)).toEqual(["c"]);
  view.begin();
  refresh();
  expect(() => view.commit("5")).toThrow(/changed/);
  view.cancel();
  view.filter({ field: "Qty", op: "blank" });
  expect(view.getSnapshot().band).toBeUndefined();
  view.clear();
  expect(view.getSnapshot().rows).toHaveLength(3);
});
it("counts actual UTF-8 bytes and only included separators", () => {
  const { view, read, refresh } = fixture();
  const rows = read();
  rows[0].values[0] = "茶".repeat(400000);
  refresh();
  expect(() => view.copy()).toThrow();
  rows[0].values[0] = "X".repeat(1048576);
  refresh();
  expect(view.copy().length).toBe(1048576);
});
it("collapses to the nearest visible neighbor of an edited extent", () => {
  const { view } = fixture();
  view.filter({ field: "Qty", op: "gt", value: 0 });
  view.select({ row: 2, column: 1 }, true);
  view.begin();
  view.commit("0");
  expect(view.getSnapshot().band?.extent).toEqual({ row: 1, column: 1 });
});
it("invalidates stale drafts even when a refresh fails", () => {
  const { view, read, refresh } = fixture();
  view.begin();
  read.mockImplementationOnce(() => {
    throw Error("Read failed");
  });
  expect(refresh).toThrow();
  expect(() => view.commit("changed")).toThrow();
});
