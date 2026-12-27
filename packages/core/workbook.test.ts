import { expect, it } from "vitest";
import {
  createWorkbook,
  readStoredCell,
  storedCells,
  parseAddress,
} from "./src/index.js";

it("preserves typed sparse values, gaps and ordered blank sheets", () => {
  const formula = { formula: "A1+1", cached: 1 };
  const values = [0, false, "", "=text", { error: "#N/A" }, formula] as const;
  const book = createWorkbook([
    {
      id: "s1",
      name: "账目",
      cells: [
        ...values.map((value, column) => ({ row: 0, column, value })),
        { ...parseAddress("XFD1048576"), value: "end" },
      ],
    },
    { id: "s2", name: "Blank" },
  ]);
  formula.formula = "changed";
  const [sheet, blank] = book.sheets;
  expect(book.revision).toBe(0);
  expect(sheet.rows).toBe(1048576);
  expect(sheet.columns).toBe(16384);
  expect(readStoredCell(sheet, parseAddress("A2"))).toBeUndefined();
  expect([...storedCells(blank)]).toEqual([]);
  expect([...storedCells(sheet)].map((c) => c.value)).toEqual([
    0,
    false,
    "",
    "=text",
    { error: "#N/A" },
    { formula: "A1+1", cached: 1 },
    "end",
  ]);
  expect(JSON.stringify(book).length).toBeLessThan(1000);
  expect(Object.isFrozen(readStoredCell(sheet, parseAddress("F1")))).toBe(true);
});
it("rejects ambiguous sheets, duplicate cells and invalid coordinates or numbers", () => {
  const source = { id: "a", name: "Tab" };
  expect(() => createWorkbook([])).toThrow();
  for (const second of [
    { ...source, id: "b", name: "TAB" },
    { ...source, name: "Tab2" },
    { id: "b", name: "/" },
  ])
    expect(() => createWorkbook([source, second])).toThrow();
  const a = { row: 0, column: 0, value: 1 };
  for (const cells of [
    [a, a],
    [{ ...a, row: -1 }],
    [{ ...a, value: NaN }],
    [{ ...a, column: 16384 }],
  ])
    expect(() => createWorkbook([{ ...source, cells }])).toThrow();
  for (const addr of ["A0", "XFE1", "A1048577", "A1X", "A01", "!B2"])
    expect(() => parseAddress(addr)).toThrow();
});
it("rejects holes and formula objects with an extra equals sign", () => {
  expect(() => createWorkbook(new Array(1))).toThrow();
  expect(() =>
    createWorkbook([
      {
        id: "a",
        name: "A",
        cells: [{ row: 0, column: 0, value: { formula: " =A1" } }],
      },
    ]),
  ).toThrow();
});

it("captures each source coordinate once, validates it and freezes the exact stored row", () => {
  let reads = 0;
  const book = createWorkbook([
    {
      id: "a",
      name: "Sales",
      cells: [
        {
          get row() {
            reads++;
            return reads === 1 ? 257 : 260;
          },
          column: 1,
          value: "Tea",
        },
      ],
    },
  ]);
  expect(reads).toBe(1);
  const sheet = book.sheets[0];
  expect(readStoredCell(sheet, { row: 257, column: 1 })).toBe("Tea");
  expect(sheet.rows).toBe(258);
  expect(Object.isFrozen(sheet.blocks[1][257])).toBe(true);
});

it("reads the exact worksheet address it validates", () => {
  const [sheet] = createWorkbook([
    {
      id: "s",
      name: "Sales",
      cells: [
        { row: 0, column: 0, value: 1 },
        { row: 1, column: 0, value: 9 },
      ],
    },
  ]).sheets;
  let row = 0;
  expect(
    readStoredCell(sheet, {
      get row() {
        return row++;
      },
      column: 0,
    }),
  ).toBe(1);
  expect(row).toBe(1);
});
