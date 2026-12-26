import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createRecordPresenter,
  createGridPresenter,
  createDataGrid,
  copySelection,
  registerCopyPolicy,
} from "./src/index.js";
const a = { row: 0, column: 0 };
function workbook() {
  const book = createWorkbook([
    {
      id: "s",
      name: "Inventory",
      cells: [
        { ...a, value: '<img>,"x"\nline' },
        { row: 0, column: 1, value: false },
        { row: 1, column: 0, value: 0 },
        { row: 1, column: 1, value: { formula: "SECRET", cached: 42 } },
        { row: 2, column: 0, value: "  =sum(A1)" },
        { row: 3, column: 0, value: { formula: "PRIVATE" } },
      ],
    },
  ]);
  return createWorkbookPresenter(createSpreadsheet({ workbook: book }));
}
it("serializes reversed ranges, protects formula source and escapes markup", () => {
  const p = workbook();
  p.select({ row: 1, column: 1 });
  p.extend(a);
  expect(copySelection(p, { format: "csv", headers: true }).text).toBe(
    'A,B\r\n"<img>,""x""\nline",FALSE\r\n0,42',
  );
  expect(copySelection(p, { format: "html" }).text).toContain("&lt;img&gt;");
  expect(copySelection(p).text).not.toContain("SECRET");
  expect(() => copySelection(p, { formulas: true })).toThrow(/permitted/);
  const off = registerCopyPolicy(p, (permission) => permission.sheetId === "s");
  expect(copySelection(p, { formulas: true, safe: false }).text).toContain(
    "=SECRET",
  );
  off();
  off();
  p.select({ row: 3, column: 0 });
  expect(copySelection(p).text).not.toContain("PRIVATE");
  p.select({ row: 2, column: 0 });
  p.extend({ row: 2, column: 1 });
  expect(copySelection(p).text).toBe("'  =sum(A1)\t");
  const typed = JSON.parse(
    copySelection(p, { format: "json", representation: "raw" }).text,
  );
  expect(typed.rows[0]).toEqual([
    { type: "text", value: "  =sum(A1)" },
    { type: "blank" },
  ]);
});
it("copies disjoint IDs in sorted order and denies partial disclosures", () => {
  const p = createRecordPresenter(
    createDataGrid({
      strict: true,
      columns: [
        { field: "x", title: "X", type: "number", nullable: true },
        {
          field: "y",
          title: "Y",
          type: "singleSelect",
          options: [{ id: "a", label: "Alpha" }],
        },
      ],
      rows: [
        { id: "z", x: null, y: "a" },
        { id: "b", x: 0, y: "a" },
        { id: "c", x: 1, y: "a" },
      ],
    }),
  );
  p.extend({ id: "b", field: "y" });
  p.sort("x");
  expect(copySelection(p).text).toBe("0\tAlpha\r\n\tAlpha");
  expect(copySelection(p, { representation: "raw" }).text).toBe("0\ta\r\n\ta");
  const off = registerCopyPolicy(p, (t) => t.id !== "z");
  expect(() => copySelection(p)).toThrow(/permitted/);
  off();
  expect(
    JSON.parse(copySelection(p, { format: "json", representation: "raw" }).text)
      .rows[1][0],
  ).toEqual({ type: "null", value: null });
});
it("includes unmounted cells, blocks oversize data and empty selections", () => {
  const p = workbook();
  p.extend({ row: 9999, column: 0 });
  expect(copySelection(p).rows).toBe(10000);
  p.extend({ row: 10000, column: 0 });
  expect(() => copySelection(p)).toThrow(/10,000/);
  const empty = createRecordPresenter(
    createDataGrid({
      strict: true,
      columns: [{ field: "x", title: "X", type: "text" }],
      rows: [],
    }),
  );
  expect(() => copySelection(empty)).toThrow(/empty/i);
  const huge = createGridPresenter(
    createSpreadsheet({
      rows: 1,
      columns: 1,
      initialData: [["🥭".repeat(300000)]],
    }),
  );
  expect(() => copySelection(huge)).toThrow(/MiB/);
});
it("guards formula-like raw error strings", () => {
  const book = createWorkbook([
    { id: "s", name: "Inventory", cells: [{ ...a, value: { error: "=1+1" } }] },
  ]);
  const p = createWorkbookPresenter(createSpreadsheet({ workbook: book }));
  expect(copySelection(p, { representation: "raw" }).text).toBe("'=1+1");
});
it("copies an internally consistent selection in an earlier editor listener", () => {
  const editor = createDataGrid({
    columns: [{ field: "x", title: "X" }],
    rows: [
      { id: "z", x: "Zed" },
      { id: "a", x: "Ava" },
    ],
  });
  let text = "";
  editor.subscribe(() => {
    text = copySelection(p).text;
  });
  const p = createGridPresenter(editor);
  p.send({ type: "sort", field: "x" });
  expect(text).toBe("Zed");
});
