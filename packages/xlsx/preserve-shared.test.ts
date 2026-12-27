import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const table = "xl/sharedStrings.xml",
  sheet = "xl/worksheets/sheet1.xml",
  catalog = "xl/worksheets/sheet2.xml";
const input = (dialect = "strict") =>
  new Uint8Array(
    readFileSync(
      new URL("./fixtures/labels-" + dialect + ".xlsx", import.meta.url),
    ),
  );
const original = ["Coffee", "Coffee", "Tea", "Cocoa", "Water", "Coffee"];
function altered(path: string, alter: (xml: string) => string) {
  const parts = unzipSync(input());
  parts[path] = strToU8(alter(strFromU8(parts[path])));
  return zipSync(parts, { mtime: new Date(2000, 0, 1) });
}
// Ordinals 0..2 are Orders A1..A3, then Catalog A1..A3.
async function update(
  bytes: Uint8Array<ArrayBuffer>,
  writes: Readonly<Record<number, string>>,
) {
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  editor.apply(
    0,
    Object.entries(writes).map(([key, value]) => ({
      sheetId: workbook.sheets[Number(key) < 3 ? 0 : 1].id,
      row: Number(key) % 3,
      column: 0,
      value,
    })),
  );
  return preservedXlsx(bytes, editor.getWorkbook());
}
function refs(bytes: Uint8Array) {
  return [...strFromU8(bytes).matchAll(/t="s"><v>([0-9]+)<\/v>/g)].map((m) =>
    Number(m[1]),
  );
}
for (const dialect of ["strict", "transitional"] as const) {
  it.each([
    ["split", { 0: "Espresso" }, [4, 0, 1, 2, 3, 0], 5, 1, true],
    ["reuse", { 0: "Tea" }, [1, 0, 1, 2, 3, 0], 4, 1, false],
    ["remove a middle item", { 2: "Coffee" }, [0, 0, 0, 2, 1, 0], 3, 2, true],
    [
      "replace all owners",
      { 0: "Tea", 1: "Tea", 5: "Tea" },
      [1, 1, 1, 2, 0, 1],
      3,
      4,
      true,
    ],
    ["replace a label in place", { 2: "Milk" }, [0, 0, 1, 2, 3, 0], 4, 0, true],
    ["swap", { 2: "Cocoa", 3: "Tea" }, [0, 0, 2, 1, 3, 0], 4, 2, false],
    [
      "rotate",
      { 2: "Water", 3: "Tea", 4: "Cocoa" },
      [0, 0, 3, 1, 2, 0],
      4,
      3,
      false,
    ],
    ["deduplicate", { 0: "Mocha", 2: "Mocha" }, [1, 0, 1, 2, 3, 0], 4, 1, true],
    ["distinct unicode", { 0: "é", 1: "é" }, [4, 5, 1, 2, 3, 0], 6, 2, true],
    [
      "first reference order",
      { 0: "Z", 1: "A", 3: "A" },
      [2, 4, 1, 4, 3, 0],
      5,
      3,
      true,
    ],
    [
      "literal escape and LF",
      { 1: "=2+2\n_x0041_ 🫖 & <Tea>" },
      [0, 4, 1, 2, 3, 0],
      5,
      1,
      true,
    ],
  ] as const)(
    dialect + " %s",
    async (_name, writes, expected, entries, reindexedCells, tableChanged) => {
      const bytes = input(dialect),
        before = bytes.slice(),
        out = await update(bytes, writes);
      expect(out).toMatchObject({
        status: "ready",
        changedCells: Object.keys(writes).length,
        editedSheets: new Set(
          Object.keys(writes).map((k) => (Number(k) < 3 ? 0 : 1)),
        ).size,
        removedCaches: 5,
        changedParts: tableChanged ? 4 : 3,
        retainedParts: tableChanged ? 4 : 5,
        sharedStrings: {
          references: 6,
          originalEntries: 4,
          entries,
          reindexedCells,
          tableChanged,
        },
      });
      expect(bytes).toEqual(before);
      if (out.status !== "ready") throw Error(out.status);
      const archive = new Uint8Array(out.bytes),
        parts = unzipSync(archive);
      expect([...refs(parts[sheet]), ...refs(parts[catalog])]).toEqual(
        expected,
      );
      const xml = strFromU8(parts[table]);
      expect(xml).toContain('count="6" uniqueCount="' + entries + '"');
      expect(xml.match(/<si>/g)).toHaveLength(entries);
      expect(xml).toContain("W&#97;ter");
      if (!tableChanged) expect(parts[table]).toEqual(unzipSync(before)[table]);
      for (const path of [sheet, catalog])
        expect(strFromU8(parts[path])).not.toContain("</f><v>");
      const { workbook } = await decodeXlsx(archive);
      expect(
        workbook.sheets.flatMap((s) =>
          [0, 1, 2].map((row) => readStoredCell(s, { row, column: 0 })),
        ),
      ).toEqual(Object.assign([...original], writes));
      expect(await preservedXlsx(archive, workbook)).toEqual({
        status: "unchanged",
      });
    },
  );
}
it("can split and then coalesce on the downloaded copy", async () => {
  const first = await update(input(), { 0: "Café" });
  if (first.status !== "ready") throw Error(first.status);
  const second = await update(new Uint8Array(first.bytes), { 0: "Coffee" });
  expect(second).toMatchObject({
    status: "ready",
    changedCells: 1,
    changedParts: 2,
    removedCaches: 0,
    sharedStrings: { originalEntries: 5, entries: 4, reindexedCells: 1 },
  });
  if (second.status !== "ready") throw Error(second.status);
  expect(unzipSync(new Uint8Array(second.bytes))[table]).toEqual(
    unzipSync(input())[table],
  );
});
it("repairs an otherwise untouched sheet when the sole logical edit frees a slot", async () => {
  const without = altered(catalog, (xml) =>
    xml.replace(/<\/f><v>\d+<\/v>/g, "</f>"),
  );
  const result = await update(without, { 2: "Coffee" });
  expect(result).toMatchObject({
    status: "ready",
    editedSheets: 1,
    changedCells: 1,
    changedParts: 4,
    removedCaches: 3,
  });
  if (result.status !== "ready") throw Error(result.status);
  const expected = strFromU8(unzipSync(without)[catalog]).replace(
    "<v>3</v>",
    "<v>1</v>",
  );
  expect(strFromU8(unzipSync(new Uint8Array(result.bytes))[catalog])).toBe(
    expected,
  );
});
it("preserves absent counts", async () => {
  const bytes = altered(table, (t) =>
    t.replace(' count="6" uniqueCount="4"', ""),
  );
  const result = await update(bytes, { 0: "Matcha" });
  expect(result.status).toBe("ready");
  if (result.status !== "ready") throw Error(result.status);
  expect(strFromU8(unzipSync(new Uint8Array(result.bytes))[table])).not.toMatch(
    /count/i,
  );
});
it.each([
  ["duplicate", table, "Cocoa", "T&#101;a"],
  ["orphan", catalog, 'r="A2" t="s"><v>3', 'r="A2" t="s"><v>0'],
  ["wrong count", table, 'count="6"', 'count="5"'],
  ["hidden comment", table, "Cocoa", "Co<!--private-->coa"],
] as const)(
  "refuses %s for shared edits without narrowing numeric-only preservation",
  async (_label, path, from, to) => {
    const bytes = altered(path, (xml) => xml.replace(from, to));
    expect(await update(bytes, { 0: "Chai" })).toEqual({
      status: "refused",
      reason: "package",
    });
    const { workbook } = await decodeXlsx(bytes);
    const editor = createWorkbookEditor(workbook);
    editor.apply(0, [
      { sheetId: workbook.sheets[0].id, row: 0, column: 1, value: 8 },
    ]);
    const result = await preservedXlsx(bytes, editor.getWorkbook());
    expect(result.status).toBe("ready");
    expect(result).not.toHaveProperty("sharedStrings");
  },
);
