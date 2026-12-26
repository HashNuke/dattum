import { it, expect, vi } from "vitest";
import {
  createDataGrid,
  createRecordPresenter,
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  createGridPresenter,
  copySelection,
  createDirtyTracker,
} from "./src/index.js";
const rows = [
  { id: "b", stock: 10 },
  { id: "a", stock: 2 },
];
const columns = [{ field: "stock", title: "Stock", type: "number" as const }];
const field = { field: "stock" };
const target = { ...field, id: "b" };
it("formats by stable ID with isolated replacements, fallback and raw copies", () => {
  const editor = createDataGrid({ strict: true, columns, rows });
  const p = createRecordPresenter(editor);
  const tracker = createDirtyTracker(editor);
  const read = () =>
    p.project({ row: 0, column: 0 }).rows.map((r) => r.cells[0].text);
  const off = p.formatters.register(
    field,
    ({ value, locale, context }) => locale + " " + value + context.unit,
  );
  p.formatters.configure("en-IN", { unit: " pcs" });
  const first = p.formatters.register(target, () => "<b>old</b>");
  const second = p.formatters.register(target, () => "<i>ten</i>");
  first();
  expect(read()).toEqual(["<i>ten</i>", "en-IN 2 pcs"]);
  expect(copySelection(p).text).toBe("<i>ten</i>");
  expect(copySelection(p, { representation: "raw" }).text).toBe("10");
  p.sort("stock");
  expect(read()).toEqual(["en-IN 2 pcs", "<i>ten</i>"]);
  second();
  second();
  expect(read()[1]).toBe("en-IN 10 pcs");
  expect(tracker.getSnapshot().dirty).toBe(false);
  editor.setField({ ...target, value: 1 });
  expect(read()[0]).toBe("en-IN 1 pcs");
  editor.undo();
  expect(read()[1]).toBe("en-IN 10 pcs");
  off();
  expect(read()).toEqual(["2", "10"]);
});
it("guards reentrant writes and returns bounded diagnostics for invalid display code", () => {
  const grid = createDataGrid({ strict: true, columns, rows });
  const p = createRecordPresenter(grid);
  p.formatters.register(field, () => {
    grid.setField({ ...target, value: 999 });
    return "bad";
  });
  expect(p.project({ row: 0, column: 0 }).rows[0].cells[0].text).toBe("10");
  expect(grid.getField(target)).toBe(10);
  p.formatters.register(field, () => {
    throw Error("private");
  });
  for (let i = 0; i < 50; i++) p.project({ row: 0, column: 0 });
  expect(p.formatters.diagnostics().length).toBeGreaterThan(0);
  expect(p.formatters.diagnostics().length).toBeLessThanOrEqual(20);
  expect(JSON.stringify(p.formatters.diagnostics())).not.toContain("private");
});
it("formats only projected cells and preserves raw draft text", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Inventory", cells: [{ row: 0, column: 0, value: 42 }] },
    ]),
  });
  const p = createWorkbookPresenter(editor);
  const fn = vi.fn(({ value }) => value + " units");
  p.formatters.register({ sheetId: "s", column: 0 }, fn);
  expect(p.project(4, 3).rows[0].cells[0].text).toBe("42 units");
  expect(fn.mock.calls.length).toBeLessThanOrEqual(4);
  expect(p.getSnapshot().draft).toBe("42");
  expect(copySelection(p).text).toBe("42 units");
});
it("preserves old flexible snapshot text and keeps display policy out of stored values", () => {
  const p = createGridPresenter(
    createSpreadsheet({ rows: 2, columns: 1, initialData: [["Tea"]] }),
  );
  const before = p.getSnapshot();
  const pos = { row: 0, column: 0 };
  p.formatters.register(pos, ({ value }) => String(value).toUpperCase());
  expect(before.display.read(pos)).toBe("Tea");
  expect(p.getSnapshot().display.read(pos)).toBe("TEA");
  p.send({ type: "beginEdit" });
  expect(p.getSnapshot().draft?.text).toBe("Tea");
});
it("limits callbacks to the visible window on 100k rows and avoids raw copy calls", () => {
  const grid = createDataGrid({
    strict: true,
    columns,
    rows: Array.from({ length: 100000 }, (_, i) => ({
      id: String(i),
      stock: i,
    })),
  });
  const p = createRecordPresenter(grid);
  let calls = 0;
  p.formatters.register(field, ({ value }) => {
    calls++;
    return value + " units";
  });
  calls = 0;
  p.project();
  expect(calls).toBe(20);
  copySelection(p, { representation: "raw" });
  expect(calls).toBe(20);
  p.select({ id: "99999", field: "stock" });
  calls = 0;
  expect(p.project().rows.at(-1)?.cells[0].text).toBe("99999 units");
  expect(calls).toBe(20);
  p.dispose();
});
it("does not accept an invalid return or reevaluate a rejected formatter on raw copy", () => {
  const grid = createDataGrid({ strict: true, columns, rows });
  const p = createRecordPresenter(grid);
  p.formatters.register(field, () => 3 as unknown as string);
  expect(p.getSnapshot().display).toBe("10");
  expect(p.formatters.diagnostics()).toContain("invalid-result");
});
it("uses the same cache-only input for displayed formula copies and projection", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Inventory",
        cells: [
          { row: 0, column: 0, value: { formula: "SECRET", cached: 12 } },
        ],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor);
  p.formatters.register(
    { sheetId: "s", column: 0 },
    ({ value }) => "$" + value,
  );
  expect(p.project(1, 1).rows[0].cells[0].text).toBe("$12");
  expect(copySelection(p).text).toBe("$12");
  expect(copySelection(p, { representation: "raw" }).text).toBe("12");
});
it("falls back synchronously for a rejected JavaScript promise without leaking a rejection", async () => {
  const p = createRecordPresenter(
    createDataGrid({ strict: true, columns, rows }),
  );
  p.formatters.register(
    field,
    () => Promise.reject(Error("private")) as unknown as string,
  );
  expect(p.getSnapshot().display).toBe("10");
  await new Promise((resolve) => setTimeout(resolve, 1));
});
