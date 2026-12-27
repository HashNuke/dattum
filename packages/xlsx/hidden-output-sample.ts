import { createWorkbook } from "@dattum/core";

/** A new workbook with the same physical positions as the independent
 * hidden-worksheet inputs. IDs are local, not package part numbers. */
export function hiddenOutputSample() {
  return createWorkbook(
    (
      [
        ["61", "Rates", "hidden", 3],
        ["7", "Orders", undefined, 5],
        ["99", "Internal", "veryHidden", 7],
        ["13", "Catalog", "visible", 11],
      ] as const
    ).map(([id, name, visibility, quantity]) => ({
      id,
      name,
      visibility,
      cells: [
        { row: 1, column: 0, value: name },
        { row: 1, column: 1, value: quantity },
        { row: 1, column: 2, value: { formula: "B2*2", cached: 98765 } },
        { row: 1, column: 3, value: true },
      ],
    })),
  );
}
