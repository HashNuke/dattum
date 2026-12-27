import {
  createSpreadsheet,
  createWorkbook,
  type StoredValue,
} from "@dattum/core";

/** Two independent worksheet relationships. The first table grows away
 * from the origin. The second keeps a doubled space inside a header. */
export function tableSample() {
  const rows = (values: StoredValue[][], r: number, c: number) =>
    values.flatMap((cells, y) =>
      cells.map((value, x) => ({ row: y + r, column: x + c, value })),
    );
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: rows(
          [
            ["Units", "Unit price", "Amount"],
            [2, 4.5],
          ],
          3,
          1,
        ),
      },
      {
        id: "stock",
        name: "Stock",
        cells: rows(
          [
            ["Item", "On  hand"],
            ["Tea", 4],
            ["Café", 11],
          ],
          0,
          0,
        ),
      },
    ]),
  });
  editor.defineTable(0, {
    name: "SalesData",
    sheetId: "sales",
    row: 3,
    column: 1,
    columns: 3,
    rows: 2,
    product: { field: "Amount", left: "Units", right: "Unit price" },
  });
  editor.appendTable(1, "SalesData", [3, 4.5]);
  editor.defineTable(2, {
    name: "Inventory",
    sheetId: "stock",
    row: 0,
    column: 0,
    columns: 2,
    rows: 3,
  });
  return editor.getWorkbook();
}
