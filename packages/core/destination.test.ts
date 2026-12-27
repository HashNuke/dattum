import { expect, it } from "vitest";
import {
  createWorkbook,
  parseCellDestination,
  resolveDestination,
} from "./src/index.js";

const book = createWorkbook([
  { id: "s", name: "Sales" },
  { id: "quarter", name: "Bob's Q1" },
  { id: "non-ascii", name: "Résumé!" },
  { id: "stocks", name: "Inventory" },
]);
const from = { book, sheetId: "s" };
const first = { row: 0, column: 0 };

it("resolves a local cell, with optional locks, at the sheet boundary", () => {
  const end = { row: 1048575, column: 16383 };
  expect(parseCellDestination("  $xfd$1048576 ")).toEqual(end);
  expect(resolveDestination(from, " $Xfd$1048576 ")).toEqual({
    kind: "range",
    sheetId: "s",
    anchor: end,
    extent: end,
  });
  expect(resolveDestination(from, "A1:$XFD1048576")).toMatchObject({
    anchor: first,
    extent: end,
  });
  expect(resolveDestination(from, "tax2026")).toMatchObject({ kind: "range" });
});

it("resolves a case-insensitive sheet name to an ID, preserving direction and quotes", () => {
  expect(resolveDestination(from, " 'BOB''s Q1'!$C$4:b$2 ")).toEqual({
    kind: "range",
    sheetId: "quarter",
    anchor: { row: 3, column: 2 },
    extent: { row: 1, column: 1 },
  });
  expect(resolveDestination(from, "'résumé!'!a1")).toMatchObject({
    sheetId: "non-ascii",
  });
  expect(resolveDestination(from, "inventory!a1")).toMatchObject({
    sheetId: "stocks",
  });
  expect(() => resolveDestination(from, "stocks!B4")).toThrow(/sheet/i);
  expect(() =>
    resolveDestination(
      {
        book: { ...book, sheets: [book.sheets[0], book.sheets[0]] },
        sheetId: "s",
      },
      "Sales!A1",
    ),
  ).toThrow(/sheet/i);
  expect(() =>
    resolveDestination({ ...from, sheetId: "obsolete" }, "B4"),
  ).toThrow(/sheet/i);
});

it.each([
  "",
  "B0",
  "B01",
  "$B",
  "$B$0",
  "XFE1",
  "b1048577",
  "A99999999",
  "SS0",
  "B 2",
  "B1:C",
  "a1:b2:d3",
  "A1:",
  ":A1",
  "1:3",
  "A:C",
  "a1,b2",
  "ß2:B2",
  "=a1",
  "A$1$",
  "B!a!a1",
  "'Bob's Q1'!B3",
  "Sales:Inventory!A1",
  "[Plan]Sales!A1",
  "'[Plan]Sales'!A1",
  "Sales!A1:Inventory!B1",
  "Inventory!B1:Z0",
  "Inventory!A1:Z1048577",
])("rejects invalid addresses and unsupported references (%s)", (input) => {
  expect(() => resolveDestination(from, input)).toThrow(RangeError);
});

it("distinguishes an unknown identifier from a bad address without creating anything", () => {
  expect(resolveDestination(from, "  Unit_price  ")).toEqual({
    kind: "unknown",
    name: "Unit_price",
  });
  expect(() => parseCellDestination("Unit_price")).toThrow(
    /A1 through XFD1048576/,
  );
  expect(() => parseCellDestination("Sales!A1")).toThrow(
    /A1 through XFD1048576/,
  );
  expect(() => parseCellDestination("A1:A1")).toThrow(/A1 through XFD1048576/);
  expect(book.revision).toBe(0);
});
