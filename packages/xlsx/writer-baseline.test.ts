import { checkWriterDialect } from "./writer-contract.js";
import { expect, it } from "vitest";
import { createHash } from "node:crypto";
import { unzipSync, strFromU8 } from "fflate";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { writerSample } from "./writer-sample.js";
import { storedCells } from "@dattum/core";

function hashParts(bytes: Uint8Array) {
  const hash = createHash("sha256");
  for (const [name, value] of Object.entries(unzipSync(bytes)).sort(
    ([a], [b]) => (a < b ? -1 : 1),
  )) {
    hash.update(name + "\0" + value.length + "\0");
    hash.update(value);
  }
  return hash.digest("hex");
}
it.each([1900, 1904] as const)(
  "preserves ordinary Transitional writer values and %i defaults",
  async (epoch) => {
    const book = writerSample(epoch);
    const bytes = encodeXlsx(book);
    checkWriterDialect(bytes, "transitional");
    checkWriterDialect(encodeXlsx(book, "formatted"), "transitional");
    const xml = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
    expect(xml).toContain("<f>$B1*2</f></c>");
    expect(xml).toContain("<f>SUM($B$1:B1)</f></c>");
    expect(xml).toContain("_x005F_x000D_");
    const { workbook, dialect } = await decodeXlsx(bytes);
    expect(dialect).toBe("transitional");
    expect(workbook.dateSystem).toBe(epoch);
    expect(workbook.sheets.map((s) => s.name)).toEqual(["Tea 茶", "Other"]);
    expect([...storedCells(workbook.sheets[0])].map((c) => c.value)).toEqual([
      "  Café 東京  ",
      5,
      { formula: "$B1*2" },
      true,
      0.125,
      "http://purl.oclc.org/ooxml/spreadsheetml/main",
      "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      { formula: "SUM($B$1:B1)" },
      "first\nsecond",
      "_x000D_",
      { error: "#N/A" },
      epoch === 1900 ? 45352 : 43890,
      "Overview",
    ]);
  },
);
it("keeps the baseline part hashes independent of ZIP timestamps", () => {
  const book = writerSample(1900);
  expect(hashParts(encodeXlsx(book))).toBe(
    "738a5fd470703bae9d979581ee9c29fe2f678b85c7f2b5ca7ee4b5c514548daa",
  );
  expect(hashParts(encodeXlsx(book, "formatted"))).toBe(
    "69247e74859f561ac8c227a2dd594effbec63156446c6e3d515d0328977fe5f9",
  );
});
