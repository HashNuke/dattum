import { it, expect } from "vitest";
import { createWorkbook, projectWorksheet } from "./src/index.js";
const book = createWorkbook([
  {
    id: "s",
    name: "Sales",
    cells: [
      { row: 0, column: 0, value: false },
      { row: 0, column: 1, value: { formula: "1+2", cached: 3 } },
      { row: 1048575, column: 16383, value: 0 },
    ],
  },
]);
it("projects bounded worksheet text with typed inspection and a cached formula label", () => {
  const top = projectWorksheet(
    book,
    "s",
    { row: 0, column: 1 },
    { row: 0, column: 0, rows: 2, columns: 3 },
  );
  expect(top.rows[0].cells.map((cell) => cell.text)).toEqual([
    "FALSE",
    "3",
    "",
  ]);
  expect(top.inspector).toMatchObject({
    address: "B1",
    kind: "formula",
    source: "=1+2",
    cached: true,
  });
  expect(top.rows[1].cells).toHaveLength(3);
  const last = projectWorksheet(
    book,
    "s",
    { row: 1048575, column: 16383 },
    { row: 1048575, column: 16383, rows: 2, columns: 3 },
  );
  expect(last.rows).toHaveLength(1);
  expect(last.rows[0].cells).toHaveLength(1);
  expect(last.inspector).toMatchObject({
    address: "XFD1048576",
    kind: "number",
    text: "0",
  });
});
it("rejects unknown sheets and oversized projection requests", () => {
  const pos = { row: 0, column: 0 };
  expect(() =>
    projectWorksheet(book, "missing", pos, { ...pos, rows: 1, columns: 1 }),
  ).toThrow();
  expect(() =>
    projectWorksheet(book, "s", pos, { ...pos, rows: 100000, columns: 30 }),
  ).toThrow();
});
