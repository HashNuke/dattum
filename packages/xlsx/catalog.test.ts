import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { it, expect } from "vitest";
import { unzipSync, strFromU8 } from "fflate";
import { storedCells } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
it("reads the label but discards the destination from the Calc catalog fixture", async () => {
  const input = new Uint8Array(
    readFileSync(new URL("./fixtures/calc-catalog.xlsx", import.meta.url)),
  );
  expect(createHash("sha256").update(input).digest("hex")).toBe(
    "1d3a25d57b0924a30761f7e7d170f16b70e69b52ad59faaa4bb124bb33608b16",
  );
  const links = strFromU8(
    unzipSync(input)["xl/worksheets/_rels/sheet1.xml.rels"],
  );
  expect(links).toContain(
    'Target="https://example.invalid/fixture/catalog" TargetMode="External"',
  );
  const result = await decodeXlsx(input);
  expect(result.workbook.sheets.map((s) => s.name)).toEqual(["Catalog"]);
  expect(
    [...storedCells(result.workbook.sheets[0])].map((c) => c.value),
  ).toEqual(["View catalog", 5, { formula: "B1*2", cached: 10 }]);
  expect(result.blocked).toEqual([]);
  expect(result.warnings.join(" ")).toMatch(/hyperlinks are omitted/i);
  expect(JSON.stringify(result)).not.toContain("example.invalid");
});
