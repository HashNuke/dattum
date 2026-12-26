import { it, expect } from "vitest";
import {
  createDataGrid,
  createGridPresenter,
  createRecordPresenter,
  selectionBand,
} from "./src/index.js";
const a = { row: 0, column: 0 },
  end = { row: 1, column: 1 };
const rows = [
  { id: "a", x: "A", y: "1" },
  { id: "b", x: "C", y: "2" },
  { id: "c", x: "B", y: "3" },
];
it("projects only outer edges in any direction with no internal seams", () => {
  const band = selectionBand({ row: 2, column: 2 }, a);
  expect(band.count).toBe(9);
  expect(band.edges(a)).toBe("tl");
  expect(band.edges(end)).toBe("");
  expect(band.edges({ row: 2, column: 2 })).toBe("br");
  expect(band.edges({ row: 3, column: 0 })).toBeUndefined();
  expect(selectionBand(a, a).edges(a)).toBe("tblr");
});
it("tracks the original record set across reordering in both record modes", () => {
  const columns = [
    { field: "x", title: "X" },
    { field: "y", title: "Y" },
  ];
  const legacy = createGridPresenter(createDataGrid({ columns, rows }));
  expect(legacy.send({ type: "select", position: end, extend: true })).toBe(
    true,
  );
  expect(legacy.getSnapshot().band.count).toBe(4);
  legacy.send({ type: "sort", field: "x" });
  const p = createRecordPresenter(
    createDataGrid({
      strict: true,
      columns: columns.map((c) => ({ ...c, type: "text" as const })),
      rows,
    }),
  );
  p.extend({ id: "b", field: "y" });
  p.sort("x");
  for (const { band } of [legacy.getSnapshot(), p.getSnapshot()]) {
    expect(band.count).toBe(4);
    expect(band.edges(a)).toBe("tbl");
    expect(band.edges(end)).toBeUndefined();
    expect(band.edges({ row: 2, column: 1 })).toBe("tbr");
    expect(band.extent).toEqual({ row: 2, column: 1 });
    expect(band.disjoint).toBe(true);
  }
  expect(p.paste("x")).toBe(false);
  p.select({ id: "a", field: "x" });
  expect(p.getSnapshot().band.count).toBe(1);
  p.dispose();
  legacy.dispose();
});
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
} from "./src/index.js";
it("does not paint exterior borders at a clipped workbook window", () => {
  const view = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
    }),
  );
  view.extend({ row: 9, column: 9 });
  expect(view.getSnapshot().band.count).toBe(100);
  expect(view.project(3, 3).rows[0].cells[0].edges).toBe("");
  view.dispose();
});
import { SELECT_CELL_COMMAND } from "./src/index.js";
it("reconciles an earlier subscriber's navigation with the live editor", () => {
  const editor = createSpreadsheet({ rows: 4, columns: 4 });
  let once = true;
  editor.subscribe(() => {
    if (once) {
      once = false;
      p.send({ type: "navigate", direction: "right" });
    }
  });
  const p = createGridPresenter(editor);
  editor.dispatchCommand(SELECT_CELL_COMMAND, { row: 2, column: 2 });
  expect(p.getSnapshot().selection).toEqual({ row: 2, column: 3 });
});
const fields = [
  { field: "x", title: "X", type: "text" as const },
  { field: "y", title: "Y", type: "text" as const },
];
it("starts a paste at the top selected ID after sorting and rejects mismatched shapes", () => {
  const grid = createDataGrid({
    strict: true,
    columns: fields,
    rows: [
      ...rows.map((r, i) => ({ ...r, x: ["B", "A", "C"][i] })),
      { id: "d", x: "D", y: "4" },
    ],
  });
  const p = createRecordPresenter(grid);
  p.select({ id: "a", field: "y" });
  p.extend({ id: "c", field: "y" });
  p.sort("x");
  expect(p.paste("1\n2\n3")).toBe(true);
  expect(grid.getState().rows.map((r) => r.y)).toEqual(["1", "2", "3", "4"]);
  expect(p.paste("0")).toBe(false);
});
it("does not paint an empty grid", () => {
  const p = createRecordPresenter(
    createDataGrid({ strict: true, columns: fields, rows: [] }),
  );
  expect(p.getSnapshot().band.count).toBe(0);
  expect(p.getSnapshot().band.hasRow(-1)).toBe(false);
});
it("keeps an empty selection empty and snapshots both coordinates before lazy iteration", () => {
  for (const empty of [
    { row: -1, column: 0 },
    { row: 0, column: -1 },
  ]) {
    const band = selectionBand(empty, end);
    expect(band.count).toBe(0);
    expect([...band.rows()]).toEqual([]);
    expect(band.hasRow(0)).toBe(false);
    expect(band.edges(a)).toBeUndefined();
  }
  const anchor = { row: 4, column: 1 };
  const band = selectionBand(anchor, end);
  anchor.row = 10;
  expect([...band.rows()]).toEqual([1, 2, 3, 4]);
  expect(band.count).toBe(4);
  expect(band.hasRow(5)).toBe(false);
});
