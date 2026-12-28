import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const orders = "xl/worksheets/sheet1.xml",
  catalog = "xl/worksheets/sheet2.xml";
const header = '<dimension ref="A1:F9"/>';
const at = { sheetId: "19", row: 8, column: 5 };
const number = { sheetId: "74", row: 0, column: 1, value: 8 };
const label = { ...at, value: "Cocoa" };

function sample(dialect = "strict") {
  return new Uint8Array(
    readFileSync(
      new URL("./fixtures/exact-ranges-" + dialect + ".xlsx", import.meta.url),
    ),
  );
}
function change(
  bytes: Uint8Array,
  transform: (xml: string) => string,
  path = catalog,
) {
  const files = unzipSync(bytes);
  const before = strFromU8(files[path]);
  const after = transform(before);
  expect(after).not.toEqual(before);
  files[path] = strToU8(after);
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
}
async function prepare(
  bytes: Uint8Array<ArrayBuffer>,
  edit: typeof number | typeof label = number,
) {
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  editor.apply(0, [edit]);
  return preservedXlsx(bytes, editor.getWorkbook());
}

for (const dialect of ["strict", "transitional"]) {
  it.each([
    ["a numeric edit", number],
    ["a shared label merge", label],
  ] as const)(
    "keeps both exact " + dialect + " declarations through %s",
    async (_, edit) => {
      const bytes = sample(dialect);
      const before = bytes.slice();
      const result = await prepare(bytes, edit);
      expect(bytes).toEqual(before);
      expect(result).toMatchObject({
        status: "ready",
        retainedSheetDimensions: 2,
        removedCaches: 3,
        changedCells: 1,
      });
      if (result.status !== "ready") throw Error(result.status);
      const output = new Uint8Array(result.bytes);
      const parts = unzipSync(output),
        original = unzipSync(bytes);
      const xml = (key: string) => strFromU8(parts[key]);
      const old = (key: string) => strFromU8(original[key]);
      const noCaches = old(orders).replace(/<\/f><v>\d+<\/v>/g, "</f>");
      expect(xml(orders)).toEqual(
        edit === number
          ? noCaches.replace('<c r="B1"><v>5', '<c r="B1"><v>8')
          : noCaches,
      );
      expect(xml(catalog)).toEqual(
        edit === label
          ? old(catalog).replace("<v>3</v>", "<v>2</v>")
          : old(catalog),
      );
      if (edit === label)
        expect(result.sharedStrings).toMatchObject({
          entries: 3,
          originalEntries: 4,
          reindexedCells: 1,
        });
      const { workbook } = await decodeXlsx(output);
      expect(readStoredCell(workbook.sheets[1], at)).toBe(
        edit === label ? "Cocoa" : "Water",
      );
      expect(readStoredCell(workbook.sheets[0], number)).toBe(
        edit === number ? 8 : 5,
      );
    },
  );
  it(
    "distinguishes an absent, exact and one-byte stale declaration on an untouched " +
      dialect +
      " sheet",
    async () => {
      const all = sample(dialect);
      const one = change(all, (x) => x.replace(header, ""));
      const none = change(
        one,
        (x) => x.replace('<dimension ref="A1:E3"/>', ""),
        orders,
      );
      const absent = await prepare(none);
      expect(absent.status).toBe("ready");
      expect(absent).not.toHaveProperty("retainedSheetDimensions");
      expect(await prepare(one)).toMatchObject({
        status: "ready",
        retainedSheetDimensions: 1,
      });
      expect(await prepare(all)).toMatchObject({
        status: "ready",
        retainedSheetDimensions: 2,
      });
      const stale = change(all, (x) => x.replace("A1:F9", "A1:F8"));
      expect(await prepare(stale)).toEqual({
        status: "refused",
        reason: "worksheet",
      });
      expect(
        await preservedXlsx(stale, (await decodeXlsx(stale)).workbook),
      ).toEqual({ status: "unchanged" });
    },
  );
}

it.each([
  ["oversized", (x: string) => x.replace("A1:F9", "A1:G9")],
  ["lowercase", (x: string) => x.replace("A1:F9", "a1:f9")],
  ["character reference", (x: string) => x.replace("A1:F9", "A1&#58;F9")],
  ["missing reference", (x: string) => x.replace(header, "<dimension/>")],
  ["duplicate", (x: string) => x.replace(header, header + header)],
  [
    "after views",
    (x: string) =>
      x.replace(header, "").replace("<sheetData>", header + "<sheetData>"),
  ],
  [
    "after metrics",
    (x: string) =>
      x
        .replace(header, '<sheetFormatPr defaultRowHeight="14"/>' + header)
        .replace(/<sheetViews>.*<\/sheetViews>/, ""),
  ],
  [
    "after rows",
    (x: string) =>
      x.replace(header, "").replace("</worksheet>", header + "</worksheet>"),
  ],
  [
    "child",
    (x: string) => x.replace(header, '<dimension ref="A1:F9"><c/></dimension>'),
  ],
  [
    "foreign attribute",
    (x: string) =>
      x.replace(header, '<dimension xml:space="preserve" ref="A1:F9"/>'),
  ],
  [
    "blank record",
    (x: string) =>
      x.replace('<c r="B3" s="1"><v>0.125</v></c>', '<c r="B3" s="1"/>'),
  ],
  [
    "merged area",
    (x: string) =>
      x.replace(
        "</worksheet>",
        '<mergeCells count="1"><mergeCell ref="B4:C4"/></mergeCells></worksheet>',
      ),
  ],
] as const)(
  "never publishes a copy for a worksheet with %s",
  async (_, mutate) => {
    const bytes = change(sample(), mutate);
    const { workbook } = await decodeXlsx(bytes);
    const editor = createWorkbookEditor(workbook);
    editor.apply(0, [number]);
    const result = await preservedXlsx(bytes, editor.getWorkbook());
    expect(result.status).toBe("refused");
    expect(result).not.toHaveProperty("bytes");
    expect(result).not.toHaveProperty("retainedSheetDimensions");
  },
);

it("retains a sparse corner and original spelling without counting cell-less rows", async () => {
  const tag = "<s:dimension ref = 'A1:XFD1048576'></s:dimension>";
  const bytes = change(sample(), (xml) =>
    xml
      .replace(
        "<worksheet xmlns=",
        '<worksheet xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns=',
      )
      .replace(header, tag)
      .replace(
        '<row r="9"><c r="F9"',
        '<row r="50" ht="20"/><row r="1048576"><c r="XFD1048576"',
      ),
  );
  const result = await prepare(bytes);
  expect(result.status).toBe("ready");
  if (result.status === "ready")
    expect(
      strFromU8(unzipSync(new Uint8Array(result.bytes))[catalog]),
    ).toContain(tag);
});

it("declines the removal of an endpoint before preparing a candidate", async () => {
  const input = sample();
  const editor = createWorkbookEditor((await decodeXlsx(input)).workbook);
  editor.apply(0, [{ ...at, value: undefined }]);
  expect(await preservedXlsx(input, editor.getWorkbook())).toMatchObject({
    status: "refused",
    reason: "edit",
  });
});

it("permits a row with height but no cell, and refuses an empty sheet that declares A1", async () => {
  const blank = change(sample(), (xml) =>
    xml
      .replace(
        /<sheetData>[\s\S]*<\/sheetData>/,
        '<sheetData><row r="50" ht="20"/></sheetData>',
      )
      .replace(header, ""),
  );
  const reduced = change(
    blank,
    (xml) =>
      xml
        .replace('count="5" uniqueCount="4"', 'count="3" uniqueCount="2"')
        .replace(/ {2}<si><t>Cocoa[\s\S]*<\/sst>/, "</sst>"),
    "xl/sharedStrings.xml",
  );
  expect(await prepare(reduced)).toMatchObject({
    status: "ready",
    retainedSheetDimensions: 1,
  });
  const declared = change(reduced, (xml) =>
    xml.replace("<sheetViews>", '<dimension ref="A1"/><sheetViews>'),
  );
  expect(await prepare(declared)).toEqual({
    status: "refused",
    reason: "worksheet",
  });
  const height = change(sample(), (x) =>
    x.replace("</sheetData>", '<row r="50" ht="20"/></sheetData>'),
  );
  expect(await prepare(height)).toMatchObject({
    status: "ready",
    retainedSheetDimensions: 2,
  });
});
