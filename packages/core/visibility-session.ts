import {
  createAuthoredWorkbook,
  createWorkbook,
  type Workbook,
} from "./src/index.js";

export const visibilityBook = createWorkbook([
  { id: "a", name: "Sales", cells: [{ row: 0, column: 0, value: 1 }] },
  { id: "b", name: "Inventory" },
  { id: "c", name: "Tax Rates", visibility: "hidden" },
  { id: "d", name: "Tax  Rates", visibility: "hidden" },
  { id: "e", name: "Internal", visibility: "veryHidden" },
]);

export function visibilitySession(workbook: Workbook = visibilityBook) {
  return createAuthoredWorkbook({
    source: "new",
    workbook,
    visibility: true,
    sheets: true,
  });
}
