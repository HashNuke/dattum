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

it("sorts empty strings with missing values last in both directions and protects blocked fields", () => {
  const view = createFilterView({
    fields: [
      { field: "Label", type: "text" },
      { field: "Amount", type: "number", blocked: "Calculated column" },
    ],
    read: () =>
      ["", "Z", "A", undefined].map((v, i) => ({
        id: String(i),
        values: [v, 3],
      })),
    subscribe: () => () => {},
    write: vi.fn(),
  });
  const ids = () => view.getSnapshot().rows.map((r) => r.id);
  view.sort("Label");
  expect(ids()).toEqual(["2", "1", "0", "3"]);
  view.sort("Label");
  expect(ids()).toEqual(["1", "2", "0", "3"]);
  view.select({ row: 0, column: 1 });
  expect(() => view.begin()).toThrow("Calculated column");
  expect(() => view.sort("Amount")).toThrow("Calculated column");
  expect(() => view.filter({ field: "Amount", op: "blank" })).toThrow(
    "Calculated column",
  );
  expect(view.getSnapshot().editing).toBe(false);
});
it("retires invalidated sources without throwing during notifications and tolerates either teardown order", () => {
  let stale = false;
  let refresh = () => {};
  const view = createFilterView({
    fields: [{ field: "Name", type: "text" }],
    read() {
      if (stale) throw Error("The header changed");
      return [{ id: "1", values: ["Name"] }];
    },
    write: vi.fn(),
    subscribe(fn) {
      refresh = fn;
      return () => {};
    },
    retireOnError: true,
  });
  view.begin();
  stale = true;
  expect(refresh).not.toThrow();
  expect(view.getSnapshot()).toMatchObject({
    status: "retired",
    reason: "The header changed",
    editing: false,
    rows: [],
    total: 0,
    band: undefined,
  });
  for (const action of [
    () => view.copy(),
    () => view.sort("Name"),
    () => view.begin(),
    () => view.commit("A"),
  ])
    expect(action).toThrow(/header/);
  view.cancel();
  view.dispose();
  expect(view.getSnapshot().status).toBe("disposed");
  expect(view.cancel).not.toThrow();
});
it("reports hidden edits, prevents nested writes and never returns stale custom copy data", () => {
  let refresh = () => {};
  let qty = 2;
  const view = createFilterView({
    fields: [{ field: "Qty", type: "number" }],
    read: () => [{ id: "1", values: [qty] }],
    subscribe(fn) {
      refresh = fn;
      return () => {};
    },
    write(_id, _field, value) {
      expect(() => view.commit("4")).toThrow(/progress/);
      expect(view.cancel).toThrow(/progress/);
      qty = Number(value);
      refresh();
    },
    display: (r, column) => "x" + r.values[column],
    copy(ids, left, right) {
      expect([ids, left, right]).toEqual([["1"], 0, 0]);
      refresh();
      return "stale";
    },
  });
  expect(view.display(0, 0)).toEqual("x2");
  expect(view.copy).toThrow(/changed/);
  view.filter({ field: "Qty", op: "gt", value: 1 });
  view.begin();
  view.commit("1");
  expect(view.getSnapshot()).toMatchObject({
    editing: false,
    rows: [],
    notice: expect.stringMatching(/hidden/),
  });
  view.clear();
  expect(view.getSnapshot().notice).toBe("");
  expect(view.display(0, 0)).toEqual("x1");
});
it("publishes the finished write once and allows observers to read displayed values", () => {
  const { view } = fixture();
  const published: string[] = [];
  view.begin();
  view.subscribe(() => published.push(view.display(0, 0)));
  view.commit("Coffee");
  expect(published).toEqual(["Coffee"]);
  expect(view.getSnapshot().editing).toBe(false);
});
it("never restores rows or returns stale text after a callback disposes the view", () => {
  const { view, refresh, read } = fixture();
  read.mockImplementationOnce(() => {
    view.dispose();
    return [{ id: "x", values: ["x", 1] }];
  });
  refresh();
  expect(view.getSnapshot()).toMatchObject({
    status: "disposed",
    rows: [],
    band: undefined,
  });
  const formatted = createFilterView({
    fields: [{ field: "Name", type: "text" }],
    read: () => [{ id: "x", values: ["x"] }],
    subscribe: () => () => {},
    display() {
      formatted.dispose();
      return "obsolete";
    },
  });
  expect(() => formatted.display(0, 0)).toThrow(/disposed|changed/i);
});
it("checks the captured field once for filters supplied through getters", () => {
  const view = createFilterView({
    fields: [
      { field: "Qty", type: "number" },
      { field: "Locked", type: "number", blocked: "Protected" },
    ],
    read: () => [{ id: "x", values: [8, 3] }],
    subscribe: () => () => {},
  });
  let count = 0;
  view.filter({
    get field() {
      return ++count === 1 ? "Qty" : "Locked";
    },
    op: "gt",
    value: 5,
  });
  expect(view.getSnapshot().filters[0].field).toBe("Qty");
  expect(view.getSnapshot().rows).toHaveLength(1);
});
it("keeps the newest read when source notifications overlap and bounds custom copy", () => {
  const { view, refresh, read } = fixture();
  read.mockImplementationOnce(() => {
    refresh();
    return [{ id: "x", values: ["old", 1] }];
  });
  refresh();
  expect(view.copy()).toBe("Tea");
  const huge = createFilterView({
    fields: [{ field: "Name", type: "text" }],
    read: () => [{ id: "x", values: ["X"] }],
    subscribe: () => () => {},
    copy: () => "字".repeat(400000),
  });
  expect(huge.copy).toThrow(/MiB/);
});
it("removes observers during publish and isolates renderer failures from successful writes", () => {
  const { view, read } = fixture();
  const log = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    view.begin();
    view.subscribe(() => {
      throw Error("Renderer unavailable");
    });
    view.subscribe(() => view.dispose());
    const render = vi.fn(() => view.display(0, 0));
    view.subscribe(render);
    expect(() => view.commit("Latte")).not.toThrow();
    expect(read()[0].values[0]).toBe("Latte");
    expect(render).not.toHaveBeenCalled();
    expect(log).toHaveBeenCalledTimes(1);
  } finally {
    log.mockRestore();
  }
});
