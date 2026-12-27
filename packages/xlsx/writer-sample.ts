import { createWorkbook, type Workbook, type StoredCell } from "@dattum/core";

/** Ordinary worksheet expected values for independent data-only and formatted
 * export checks. Deliberately stale input caches must never reach the file. */
export function writerSample(epoch: 1900 | 1904): Workbook {
  const cells: StoredCell[] = [
    { row: 0, column: 0, value: "  Café 東京  " },
    { row: 0, column: 1, value: 5 },
    { row: 0, column: 2, value: { formula: "$B1*2", cached: 99 } },
    { row: 0, column: 3, value: true },
    { row: 0, column: 4, value: 0.125 },
    {
      row: 1,
      column: 0,
      value: "http://purl.oclc.org/ooxml/spreadsheetml/main",
    },
    {
      row: 1,
      column: 1,
      value: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    },
    { row: 1, column: 2, value: { formula: "SUM($B$1:B1)", cached: 3 } },
    { row: 2, column: 0, value: "first\nsecond" },
    { row: 2, column: 1, value: "_x000D_" },
    { row: 2, column: 2, value: { error: "#N/A" } },
    { row: 2, column: 3, value: epoch === 1900 ? 45352 : 43890 },
    { row: 3, column: 0, value: "Overview" },
  ];
  const sheetId = "tea";
  const book = createWorkbook(
    [
      { id: sheetId, name: "Tea 茶", cells },
      { id: "two", name: "Other" },
    ],
    epoch,
    [
      { sheetId, row: 0, column: 4, rows: 2, columns: 1, code: "0.0%" },
      { sheetId, row: 2, column: 3, rows: 1, columns: 1, code: "yyyy-mm-dd" },
      {
        sheetId,
        row: 0,
        column: 1,
        rows: 1,
        columns: 1,
        appearance: {
          bold: true,
          color: "#134987",
          fill: "#FFEECC",
          border: "#2259AA",
          align: "center",
        },
      },
    ],
  );
  return {
    ...book,
    layout: [
      { kind: "merge", sheetId, row: 3, column: 0, rows: 1, columns: 2 },
      { kind: "width", sheetId, column: 0, pixels: 210 },
    ],
  };
}
