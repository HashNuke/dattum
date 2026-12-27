import {
  createCommand,
  createWorkbook,
  createSpreadsheet,
  readStoredCell,
  type WorkbookEditor,
  type WorkbookValidator,
} from "@dattum/core";
export function inventory() {
  const sample = [
    ["Product", "Stock", "Reserved", "Available", "Location"],
    ["Lamp", 24, 4, { formula: "B2-C2", cached: 20 }, "Studio"],
    ["Tray", 16, 1, { formula: "B3-C3", cached: 15 }, "Warehouse"],
    ["Mirror", 8, 5, { formula: "B4-C4", cached: 3 }, "Showroom"],
    ["Clock", 32, 7, { formula: "B5-C5", cached: 25 }, "Studio"],
  ];
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        name: "Inventory",
        id: "inventory",
        cells: sample.flatMap((values, row) =>
          values.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
}
/** The sample constrains Stock on its four product rows, independent of the selected cell. */
export const stockRule: WorkbookValidator = (changes) => {
  const operationIndex = changes.findIndex(
    (c) =>
      c.sheetId === "inventory" &&
      c.row >= 1 &&
      c.row <= 4 &&
      c.column === 1 &&
      (typeof c.value !== "number" || c.value < 0),
  );
  return operationIndex < 0
    ? []
    : [
        {
          operationIndex,
          field: "value",
          code: "stock",
          message: "Stock must be a nonnegative number",
        },
      ];
};
export const RESTOCK = createCommand<{ sheetId: string; row: number }>(
  "restock",
);
export function installRestock(editor: WorkbookEditor) {
  return editor.registerCommand(RESTOCK, ({ sheetId, row }) => {
    if (sheetId !== "inventory" || row < 1 || row > 4 || !Number.isInteger(row))
      return false;
    const book = editor.getWorkbook();
    const sheet = book.sheets.find((s) => s.id === sheetId);
    if (!sheet) return false;
    const target = { sheetId, row, column: 1 };
    const value = readStoredCell(sheet, target);
    if (typeof value !== "number") return false;
    editor.apply(book.revision, [{ ...target, value: value + 10 }]);
    return true;
  });
}
