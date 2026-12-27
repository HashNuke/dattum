import { expect, it } from "vitest";
import { encodeXlsx } from "../../../packages/xlsx/src/export.js";
import { decodeXlsx } from "../../../packages/xlsx/src/import.js";
import { salesTable } from "./sales-table";
import { verifySales } from "./verify-sales";

it.each(["strict", "transitional"] as const)(
  "checks all reopened %s sales in source order after filtering and appending",
  async (dialect) => {
    const model = salesTable();
    try {
      model.sort();
      model.setFilters([{ field: "Product", op: "equals", value: "Tea" }]);
      model.append();
      const book = model.editor.getWorkbook();
      const file = encodeXlsx(book, "formatted", undefined, dialect);
      const { workbook } = await decodeXlsx(file);
      expect(model.getSnapshot().rows).toHaveLength(3);
      expect(verifySales(book, workbook)).toEqual({ rows: 5, total: 45 });
      expect(workbook.revision).toBe(0);
    } finally {
      model.dispose();
    }
  },
);

it("rejects a changed text field even when the record count and grand total still match", () => {
  const model = salesTable();
  const changed = salesTable(false, [
    ["North", "Tea", 2, 4.5],
    ["East", "Coffee", 1, 6],
    ["West", "Tea", 3, 4.5],
    ["West", "Coffee", 2, 6],
  ]);
  try {
    expect(changed.getSnapshot().total).toBe(model.getSnapshot().total);
    expect(() =>
      verifySales(model.editor.getWorkbook(), changed.editor.getWorkbook()),
    ).toThrow(/sales/i);
  } finally {
    model.dispose();
    changed.dispose();
  }
});
