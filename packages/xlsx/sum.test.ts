import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbook, readStoredCell } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";

const calc = new Uint8Array(
  readFileSync(new URL("./fixtures/calc-sum.xlsx", import.meta.url)),
);
const xml = "xl/worksheets/sheet1.xml";
const book = (formula: string) =>
  createWorkbook([
    {
      id: "s",
      name: "Totals",
      cells: [
        { row: 0, column: 0, value: 2 },
        { row: 1, column: 0, value: 3 },
        { row: 2, column: 0, value: { formula, cached: 999 } },
      ],
    },
  ]);

it("reads Calc's local sums and mixed anchors without promoting cached results", async () => {
  const { workbook, blocked, warnings } = await decodeXlsx(calc);
  const sheet = workbook.sheets[0];
  expect(sheet.name).toBe("Local sums");
  expect(readStoredCell(sheet, { row: 2, column: 0 })).toEqual({
    formula: "SUM(A1:A2)",
    cached: 5,
  });
  expect(readStoredCell(sheet, { row: 0, column: 1 })).toEqual({
    formula: "SUM($A1:A$2)",
    cached: 5,
  });
  expect(blocked.join(" ")).not.toMatch(/formula/i);
  expect(warnings.join(" ")).toMatch(/cache/i);
});

it("retains a single bounded SUM range exactly and requests recalculation", async () => {
  for (const source of [
    "SUM(A1:A2)",
    "sum(a1:a2)",
    "Sum($A$2:$A1)",
    "SUM(A$1:$A$2)",
    "SUM(XFC1048575:XFD1048576)",
    "SUM(B1:B1)",
  ]) {
    const bytes = encodeXlsx(book(source), "formatted");
    const parts = unzipSync(bytes);
    expect(strFromU8(parts[xml])).toContain("<f>" + source + "</f></c>");
    expect(strFromU8(parts["xl/workbook.xml"])).toContain('fullCalcOnLoad="1"');
    const { workbook, blocked } = await decodeXlsx(bytes);
    expect(blocked).toEqual([]);
    expect(readStoredCell(workbook.sheets[0], { row: 2, column: 0 })).toEqual({
      formula: source,
    });
  }
});

it("blocks export and marks unsupported ranges on import", async () => {
  for (const source of [
    "sum()",
    "SUM(A1)",
    "SUM(A1,A2)",
    "SUM( A1:A2 )",
    "SUM((A1:A2))",
    "SUM(A1:A2)+1",
    "SUM(A1:A2)\n",
    "SUM(A:A)",
    "SUM(1:3)",
    "SUM(A1:XFE1)",
    "SUM(A1048577:A1)",
    "SUM(A0:B1)",
    "SUM(A01:A2)",
    "SUM(Sales!A1:A2)",
    "SUM(A1:Sheet1!B2)",
    "SUM([1]Sales!A1:A2)",
    "SUM(INDIRECT(A1))",
    "SUM(Costs)",
    "SUM(A1:A2:B3)",
  ]) {
    expect(() => encodeXlsx(book(source), "formatted"), source).toThrow(/A3/);
    const parts = unzipSync(calc);
    parts[xml] = strToU8(
      strFromU8(parts[xml]).replace("SUM(A1:A2)", () => source),
    );
    const { blocked } = await decodeXlsx(zipSync(parts));
    expect(blocked.join(" "), source).toMatch(/formula/i);
  }
});

it("identifies an unsupported formula on another worksheet by name and address", () => {
  const workbook = createWorkbook([
    {
      id: "a",
      name: "West sales",
      cells: [{ row: 1, column: 1, value: { formula: "IF(A2,1,0)" } }],
    },
    { id: "b", name: "Inventory", cells: [{ row: 1, column: 1, value: 24 }] },
  ]);
  expect(() => encodeXlsx(workbook, "formatted")).toThrow(
    /Cannot safely export cell B2 on .*West sales.*formula.*SUM/i,
  );
});
