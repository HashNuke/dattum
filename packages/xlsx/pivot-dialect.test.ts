import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { readStoredCell } from "@dattum/core";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";

const sample = new Uint8Array(
  readFileSync("packages/xlsx/fixtures/pivot-strict.xlsx"),
);
const cache = "xl/pivotCache/pivotCacheDefinition1.xml";
const records = "xl/pivotCache/pivotCacheRecords1.xml";
const report = "xl/pivotTables/pivotTable1.xml";
const strictNS = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const strictRel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const transitionalNS =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const transitionalRel =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function alter(bytes: Uint8Array, changes: string[][]) {
  const files = unzipSync(bytes);
  for (const [name, from, to] of changes) {
    const xml = strFromU8(files[name]);
    expect(xml).toContain(from);
    files[name] = strToU8(xml.replace(from, to));
  }
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
}

it("reads the synthetic Strict report with an independent cache and arbitrary sheet IDs", async () => {
  expect(createHash("sha256").update(sample).digest("hex")).toBe(
    "a8e6c8dbaec8538516f8c665faf8fa22c49e986e67cc7d8af5944ed4d1a30dd4",
  );
  const result = await decodeXlsx(sample);
  expect(result.dialect).toBe("strict");
  expect(result.pivot).toEqual({
    sourceSheetId: "7",
    sheetId: "11",
    range: "A1:E5",
    definition: {
      row: "Region",
      column: "Product",
      value: "Amount",
      aggregate: "sum",
    },
  });
  expect(result.workbook.tables?.length ?? 0).toBe(0);
  expect(readStoredCell(result.workbook.sheets[1], { row: 4, column: 3 })).toBe(
    40.5,
  );
  expect(result.blocked.join()).toContain("Pivot");
  expect(
    result.observedParts
      .filter((x) => x.type.includes("/pivot"))
      .map((x) => [x.owner, x.path])
      .sort(),
  ).toEqual(
    [
      ["xl/workbook.xml", cache],
      ["xl/worksheets/sheet2.xml", report],
      [report, cache],
      [cache, records],
    ].sort(),
  );
});
for (const dialect of ["strict", "transitional"] as const) {
  const model = salesTable();
  const book = model.editor.getWorkbook();
  const file = encodeXlsx(
    book,
    "formatted",
    {
      source: "SalesData",
      sheetId: "summary",
      revision: book.revision,
      definition: model.getSnapshot().pivot.definition,
    },
    dialect,
  );
  it(`recognizes both the ${dialect} source table and the native report`, async () => {
    const result = await decodeXlsx(file);
    expect(result.workbook.tables?.[0]).toMatchObject({
      name: "SalesData",
      product: { field: "Amount" },
    });
    expect(result.pivot?.definition.value).toBe("Amount");
    expect(result.blocked.join()).toContain("Pivot");
  });
  const [sheet, other, rel, wrong] =
    dialect === "strict"
      ? [strictNS, transitionalNS, strictRel, transitionalRel]
      : [transitionalNS, strictNS, transitionalRel, strictRel];
  it.each([
    [cache, sheet, other],
    [records, sheet, other],
    [report, sheet, other],
    [cache, rel, wrong],
    ["xl/pivotTables/_rels/pivotTable1.xml.rels", rel, wrong],
    ["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", rel, wrong],
  ])(`refuses a ${dialect} contradiction in %s`, async (...change) => {
    await expect(decodeXlsx(alter(file, [change]))).rejects.toMatchObject({
      code: "conflict",
    });
  });
  it(`detects ${dialect} mixed records even when grouping is unsupported`, async () => {
    await expect(
      decodeXlsx(
        alter(file, [
          [report, 'subtotal="sum"', 'subtotal="count"'],
          [records, sheet, other],
        ]),
      ),
    ).rejects.toMatchObject({ code: "conflict" });
  });
  it.each([
    [records, '<x v="0"', '<x v="1"'],
    [cache, 'type="worksheet"', 'type="external"'],
    [report, 'subtotal="sum"', 'subtotal="count"'],
    ["xl/worksheets/sheet2.xml", "<v>40.5</v>", "<v>41</v>"],
  ])(
    `keeps ${dialect} cells and restrictions for unsupported %s`,
    async (...change) => {
      const result = await decodeXlsx(alter(file, [change]));
      expect(result.pivot).toBeUndefined();
      expect(result.warnings.join()).toContain("Pivot");
      expect(result.blocked.join()).toContain("Pivot");
      expect(result.workbook.tables?.[0].name).toBe("SalesData");
    },
  );
}
it("checks native markup before falling back to the cells of an unsupported source", async () => {
  await expect(
    decodeXlsx(
      alter(sample, [
        ["xl/worksheets/sheet1.xml", "<v>9</v>", "<f>1+Summary!D5</f><v>9</v>"],
        [records, strictNS, transitionalNS],
      ]),
    ),
  ).rejects.toMatchObject({ code: "conflict" });
});
it("requires the report and workbook to own the same cache definition", async () => {
  const parts = unzipSync(sample);
  const duplicate = "xl/pivotCache/second.xml";
  parts[duplicate] = parts[cache];
  const updated = alter(zipSync(parts, { mtime: new Date(2000, 0, 1) }), [
    [
      "[Content_Types].xml",
      "</Types>",
      '<Override PartName="/' +
        duplicate +
        '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>',
    ],
    [
      "xl/pivotTables/_rels/pivotTable1.xml.rels",
      "pivotCacheDefinition1.xml",
      "second.xml",
    ],
  ]);
  const result = await decodeXlsx(updated);
  expect(result.blocked.join()).toContain("Pivot");
  expect(result.pivot).toBeUndefined();
  await expect(
    decodeXlsx(alter(updated, [[duplicate, strictNS, transitionalNS]])),
  ).rejects.toMatchObject({ code: "conflict" });
});
it("checks mixed report markup even for duplicate links", async () => {
  const mixed = alter(sample, [
    [
      "xl/worksheets/_rels/sheet2.xml.rels",
      "</Relationships>",
      '<Relationship Id="extra" Type="' +
        strictRel +
        '/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>',
    ],
    [report, strictNS, transitionalNS],
  ]);
  await expect(decodeXlsx(mixed)).rejects.toMatchObject({ code: "conflict" });
});
it("keeps unknown links out of the list of observed sources", async () => {
  const unknown = "https://example.invalid/pivotPreview";
  const result = await decodeXlsx(
    alter(sample, [
      [
        "xl/pivotTables/_rels/pivotTable1.xml.rels",
        strictRel + "/pivotCacheDefinition",
        unknown,
      ],
    ]),
  );
  expect(result.blocked.join()).toContain("Pivot");
  expect(result.pivot).toBeUndefined();
  expect(result.observedParts.map((x) => x.type)).not.toContain(unknown);
});

it.each([cache, records, report])(
  "distinguishes malformed XML in %s from a well-formed unsupported pivot",
  async (part) => {
    const bytes = unzipSync(sample)[part];
    const xml = strFromU8(bytes);
    for (const damaged of [
      // End-of-stream error, mismatched close, and a wrong part root.
      bytes.slice(0, -1),
      strToU8(xml.replace(/<\/\w+>$/, "</other>")),
      strToU8('<other xmlns="' + strictNS + '"/>'),
      // The decoder can fail in a streaming chunk or only on flush.
      new Uint8Array([...bytes, 0xff]),
      new Uint8Array([...bytes, 0xe2]),
    ]) {
      const files = unzipSync(sample);
      files[part] = damaged;
      await expect(
        decodeXlsx(zipSync(files, { mtime: new Date(2000, 0, 1) })),
      ).rejects.toMatchObject({
        code: "corrupt",
      });
    }
  },
);

it.each([0, 1])(
  "refuses to rebuild a pivot when worksheet %i is hidden, including the replaced destination",
  (index) => {
    const model = salesTable();
    const book = model.editor.getWorkbook();
    const sheets = book.sheets.map((sheet, i) =>
      i === index ? { ...sheet, visibility: "hidden" as const } : sheet,
    );
    expect(() =>
      encodeXlsx(
        { ...book, sheets },
        "formatted",
        {
          source: "SalesData",
          sheetId: "summary",
          revision: book.revision,
          definition: model.getSnapshot().pivot.definition,
        },
        "strict",
      ),
    ).toThrow(expect.objectContaining({ code: "unsupported" }));
  },
);
