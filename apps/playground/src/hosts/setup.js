import { createSpreadsheet, createWorkbook, homeRibbon } from "@dattam/core";
import "@dattam/dom/style.css";

/** @param {string} name */
export function sample(name = "Tea") {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Inventory",
        cells: [{ row: 0, column: 0, value: name }],
      },
    ]),
  });
  editor.registerValidator((changes) => {
    const operationIndex = changes.findIndex((c) => c.value === "!");
    return operationIndex < 0
      ? []
      : [
          {
            operationIndex,
            field: "value",
            code: "name",
            message: "Use a product name",
          },
        ];
  });
  return editor;
}
/**
 * @param {import("@dattam/core").WorkbookEditor} editor
 * @param {boolean} enabled
 * @returns {import("@dattam/core").WorksheetMenuConfig}
 */
export function configuration(editor, enabled) {
  if (!enabled) return { ribbon: true };
  const id = "inventory:restock";
  return {
    ribbon: [...homeRibbon, { label: "Inventory", items: [id] }],
    commands: [
      {
        id,
        label: "Restock",
        run() {
          editor.apply(editor.getChangeRevision(), [
            { sheetId: "s", row: 1, column: 1, value: "In stock" },
          ]);
        },
      },
    ],
  };
}
