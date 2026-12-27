import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  readStoredCell,
  type Workbook,
} from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";
import { preservedXlsx } from "./src/preserve-output.js";

const book = "xl/workbook.xml",
  sheet = "xl/worksheets/sheet1.xml",
  relations = "xl/_rels/workbook.xml.rels",
  manifest = "[Content_Types].xml";
const input = (name = "dialect-strict") =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const recalc = '<calcPr fullCalcOnLoad="1"/>';
const edit = (workbook: Workbook) => {
  const editor = createWorkbookEditor(workbook);
  editor.apply(0, [
    { sheetId: workbook.sheets[0].id, row: 0, column: 1, value: 8 },
  ]);
  return editor;
};
const rewrite = (path: string, from: string, to: string) => {
  const files = unzipSync(input());
  const xml = strFromU8(files[path]);
  expect(xml).toContain(from);
  files[path] = strToU8(xml.replace(from, to));
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
};
for (const dialect of ["strict", "transitional"] as const) {
  for (const name of ["dialect", "metadata"]) {
    it(
      "reverses the exact changes in " +
        name +
        " " +
        dialect +
        " without touching source bytes or the edited document",
      async () => {
        const bytes = input(name + "-" + dialect),
          original = bytes.slice();
        const session = edit((await decodeXlsx(bytes)).workbook);
        const current = session.getWorkbook();
        const before = structuredClone(current);
        const result = await preservedXlsx(bytes, current);
        expect(bytes).toEqual(original);
        expect(current).toEqual(before);
        expect(result).toMatchObject({
          status: "ready",
          dialect,
          changedCells: 1,
          editedSheets: 1,
          changedParts: 2,
          retainedParts: 5,
          removedCaches: 1,
          recalculation: true,
          sourceLocation: name === "metadata",
          documentIds: name === "metadata",
        });
        if (result.status !== "ready") throw Error(result.status);
        const after = unzipSync(new Uint8Array(result.bytes));
        expect(strFromU8(after[sheet])).toContain('<c r="B1"><v>8</v></c>');
        expect(strFromU8(after[sheet])).toContain('<c r="C1"><f>B1*2</f></c>');
        after[sheet] = strToU8(
          strFromU8(after[sheet])
            .replace("<v>8</v>", "<v>5</v>")
            .replace("</f>", "</f><v>10</v>"),
        );
        after[book] = strToU8(strFromU8(after[book]).replace(recalc, ""));
        expect(after).toEqual(unzipSync(original));
        for (const ms of [
          result.decodeMs,
          result.compareMs,
          result.rewriteMs,
          result.verifyMs,
        ])
          expect(ms).toBeGreaterThanOrEqual(0);
        const reopened = (await decodeXlsx(new Uint8Array(result.bytes)))
          .workbook;
        expect(reopened.formats).toEqual(current.formats);
        expect(
          readStoredCell(reopened.sheets[0], { row: 0, column: 2 }),
        ).toEqual({ formula: "B1*2" });
      },
    );
    it(
      "keeps a boolean and a formatted value typed in " + name + " " + dialect,
      async () => {
        const bytes = input(name + "-" + dialect),
          source = (await decodeXlsx(bytes)).workbook,
          editor = createWorkbookEditor(source);
        editor.apply(0, [
          { sheetId: "1", row: 0, column: 3, value: false },
          { sheetId: "1", row: 0, column: 4, value: 0.25 },
        ]);
        const result = await preservedXlsx(bytes, editor.getWorkbook());
        expect(result).toMatchObject({
          status: "ready",
          changedCells: 2,
          editedSheets: 1,
        });
        if (result.status !== "ready") throw Error(result.status);
        const text = strFromU8(unzipSync(new Uint8Array(result.bytes))[sheet]);
        expect(text).toContain('<c r="D1" t="b"><v>0</v></c>');
        expect(text).toContain('<c r="E1" s="1"><v>0.25</v></c>');
      },
    );
  }
  it(
    "writes an edited Dattum-authored input without introducing calculation changes in " +
      dialect,
    async () => {
      const source = createWorkbook(
        [{ id: "s", name: "Sales", cells: [{ row: 0, column: 1, value: 5 }] }],
        1900,
        [
          {
            sheetId: "s",
            row: 0,
            column: 1,
            rows: 1,
            columns: 1,
            code: "0.0%",
          },
        ],
      );
      const bytes = encodeXlsx(source, "formatted", undefined, dialect);
      const result = await preservedXlsx(
        bytes,
        edit((await decodeXlsx(bytes)).workbook).getWorkbook(),
      );
      expect(result).toMatchObject({
        status: "ready",
        changedParts: 1,
        removedCaches: 0,
        recalculation: false,
      });
      if (result.status !== "ready") throw Error(result.status);
      const after = unzipSync(new Uint8Array(result.bytes));
      expect(after[book]).toEqual(unzipSync(bytes)[book]);
      expect(after["xl/styles.xml"]).toEqual(unzipSync(bytes)["xl/styles.xml"]);
    },
  );
}
it("clears every supported formula cache, including on an unedited worksheet", async () => {
  const files = unzipSync(input()),
    other = "xl/worksheets/other.xml";
  const xml = (path: string) => strFromU8(files[path]);
  files[other] = strToU8(
    xml(sheet)
      .replace(/<c r="A1".*?<\/c>/, "")
      .replace("B1*2", "SUM($B$1:B1)")
      .replace(">10<", ">5<")
      .replace(">5<", ">5.000<"),
  );
  files[book] = strToU8(
    xml(book).replace(
      "</sheets>",
      '<sheet name="Next" sheetId="2" via:id="next"/></sheets>',
    ),
  );
  files[relations] = strToU8(
    xml(relations).replace(
      /<Relationship Id="first"[^>]+\/>/,
      (s) => s + s.replace("first", "next").replace("sheet1.xml", "other.xml"),
    ),
  );
  files[manifest] = strToU8(
    xml(manifest).replace(
      /<Override PartName="\/xl\/worksheets[^>]+\/>/,
      (s) => s + s.replace("sheet1.xml", "other.xml"),
    ),
  );
  const bytes = zipSync(files, { mtime: new Date(2000, 0, 1) });
  const editor = edit((await decodeXlsx(bytes)).workbook);
  const result = await preservedXlsx(bytes, editor.getWorkbook());
  expect(result).toMatchObject({
    status: "ready",
    editedSheets: 1,
    removedCaches: 2,
    changedParts: 3,
  });
  if (result.status !== "ready") throw Error(result.status);
  const after = unzipSync(new Uint8Array(result.bytes));
  expect(strFromU8(after[other])).toBe(
    xml(other).replace("</f><v>5</v>", "</f>"),
  );
});
it("binds Office identifier disclosure to the sheet even without workbook annotation", async () => {
  const files = unzipSync(input());
  files[sheet] = unzipSync(input("metadata-strict"))[sheet];
  const bytes = zipSync(files, { mtime: new Date(2000, 0, 1) });
  const editor = edit((await decodeXlsx(bytes)).workbook);
  expect(await preservedXlsx(bytes, editor.getWorkbook())).toMatchObject({
    status: "ready",
    documentIds: true,
    sourceLocation: false,
  });
});
it("reports an unchanged document after undo and rechecks every change after redo", async () => {
  const bytes = input(),
    source = (await decodeXlsx(bytes)).workbook;
  const editor = edit(source);
  const prepare = () => preservedXlsx(bytes, editor.getWorkbook());
  expect(await preservedXlsx(bytes, source)).toEqual({ status: "unchanged" });
  editor.undo();
  expect(await prepare()).toEqual({ status: "unchanged" });
  editor.redo();
  expect(await prepare()).toMatchObject({ status: "ready" });
  editor.apply(editor.getWorkbook().revision, [
    { sheetId: "1", row: 0, column: 0, value: "Tea" },
  ]);
  expect(await prepare()).toMatchObject({
    status: "ready",
    changedCells: 2,
    sharedStrings: { references: 1, entries: 1 },
  });
  editor.apply(editor.getWorkbook().revision, [
    { sheetId: "1", row: 2, column: 1, value: "New cell" },
  ]);
  expect(await prepare()).toEqual({ status: "refused", reason: "edit" });
  editor.undo();
  expect(await prepare()).toMatchObject({ status: "ready" });
});
it.each([
  [book, "</workbook>", '<calcPr calcMode="manual"/></workbook>', "workbook"],
  [sheet, "</worksheet>", "<sheetProtection/></worksheet>", "worksheet"],
  [sheet, "B1*2", "Unknown(B1)", "formula"],
  [sheet, "B1*2", "Sheet2!A1", "formula"],
  [sheet, "B1*2", "SUM(B:B)", "formula"],
  [sheet, "<v>5</v>", "<v>&#53;</v>", "worksheet"],
  [
    manifest,
    "</Types>",
    '<Default Extension="csv" ContentType="text/csv"/></Types>',
    "package",
  ],
])(
  "declines the entire operation for %s with %s to %s",
  async (path, from, to, reason) => {
    const bytes = rewrite(path, from, to);
    const edited = edit((await decodeXlsx(bytes)).workbook).getWorkbook();
    expect(await preservedXlsx(bytes, edited)).toEqual({
      status: "refused",
      reason,
    });
  },
);
it("refuses a Calc export with unreviewed features without changing the original", async () => {
  const bytes = input("typed-calc"),
    copy = bytes.slice();
  const source = (await decodeXlsx(bytes)).workbook,
    editor = createWorkbookEditor(source);
  editor.apply(0, [
    { sheetId: source.sheets[0].id, row: 1, column: 2, value: 24 },
  ]);
  expect(await preservedXlsx(bytes, editor.getWorkbook())).toEqual({
    status: "refused",
    reason: "package",
  });
  expect(bytes).toEqual(copy);
});
it("retains normal archive error handling for a corrupt template", async () => {
  const doc = (await decodeXlsx(input())).workbook;
  await expect(preservedXlsx(input().slice(0, -8), doc)).rejects.toMatchObject({
    code: "corrupt",
  });
});
it("produces the same edited bytes on retry, even after reopening an uncached worksheet", async () => {
  const bytes = rewrite(sheet, "</f><v>10</v>", "</f>");
  const source = (await decodeXlsx(bytes)).workbook;
  const prepare = () => preservedXlsx(bytes, edit(source).getWorkbook());
  const first = await prepare();
  expect(first).toMatchObject({
    status: "ready",
    removedCaches: 0,
    recalculation: true,
  });
  if (first.status !== "ready") throw Error(first.status);
  const retry = await prepare();
  expect(retry).toMatchObject({ status: "ready", bytes: first.bytes });
});

it("avoids a DOS timestamp transition during both input construction and output", async () => {
  let now = Date.now();
  const clock = vi.spyOn(Date, "now").mockImplementation(() => (now += 2000));
  try {
    const bytes = rewrite(sheet, ">5<", ">5.00<");
    const editor = edit((await decodeXlsx(bytes)).workbook);
    expect(await preservedXlsx(bytes, editor.getWorkbook())).toMatchObject({
      status: "ready",
    });
  } finally {
    clock.mockRestore();
  }
});
it("preserves the Open XML SDK workbook default and qualified cell tags", async () => {
  const original = input("sdk-orders");
  const imported = await decodeXlsx(original);
  expect(imported.dialect).toBe("transitional");
  expect(imported.workbook.sheets[0].name).toBe("Orders");
  const edited = edit(imported.workbook);
  const result = await preservedXlsx(original, edited.getWorkbook());
  expect(result).toMatchObject({
    status: "ready",
    removedCaches: 1,
    changedCells: 1,
    changedParts: 2,
    retainedParts: 4,
    documentIds: false,
    sourceLocation: false,
  });
  if (result.status !== "ready") throw Error(result.status);
  const expected = unzipSync(original);
  expected[book] = strToU8(
    strFromU8(expected[book]).replace(
      "</x:sheets>",
      '</x:sheets><x:calcPr fullCalcOnLoad="1"/>',
    ),
  );
  expected[sheet] = strToU8(
    strFromU8(expected[sheet])
      .replace("<x:v>5</x:v>", "<x:v>8</x:v>")
      .replace("<x:v>10</x:v>", ""),
  );
  expect(unzipSync(new Uint8Array(result.bytes))).toEqual(expected);
});
it("refuses other XML content types even when all effective mappings are known", async () => {
  const original = rewrite(
    manifest,
    "</Types>",
    '<Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
  );
  const edited = edit((await decodeXlsx(original)).workbook);
  expect(await preservedXlsx(original, edited.getWorkbook())).toEqual({
    status: "refused",
    reason: "package",
  });
});
