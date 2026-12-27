import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const book = "xl/workbook.xml",
  orders = "xl/worksheets/sheet1.xml",
  catalog = "xl/worksheets/sheet2.xml";
const window = '<workbookView firstSheet="0" activeTab="1"/>',
  views = "<bookViews>" + window + "</bookViews>",
  flag = '<sheetView workbookViewId="0" tabSelected="1"/>',
  group = "<sheetViews>" + flag + "</sheetViews>";
const input = (dialect: string) =>
  new Uint8Array(
    readFileSync(
      new URL("./fixtures/opening-" + dialect + ".xlsx", import.meta.url),
    ),
  );

type Substitution = [string, string, string];
function variant(dialect: string, ...edits: Substitution[]) {
  const files = unzipSync(input(dialect));
  for (const [part, from, to] of edits) {
    const text = strFromU8(files[part]);
    expect(text).toContain(from);
    files[part] = strToU8(text.replace(from, to));
  }
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
}

async function prepare(bytes: Uint8Array<ArrayBuffer>, text = false) {
  const before = bytes.slice();
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  editor.apply(0, [
    {
      sheetId: workbook.sheets[0].id,
      row: 0,
      column: text ? 0 : 1,
      value: text ? "Mocha" : 8,
    },
  ]);
  const result = await preservedXlsx(bytes, editor.getWorkbook());
  expect(bytes).toEqual(before);
  return result;
}

for (const dialect of ["strict", "transitional"]) {
  it.each([false, true])(
    "keeps the original " +
      dialect +
      " view and removes every old cache, shared edit %s",
    async (text) => {
      const bytes = input(dialect);
      const result = await prepare(bytes, text);
      expect(result).toMatchObject({
        status: "ready",
        changedCells: 1,
        changedParts: text ? 4 : 3,
        removedCaches: 5,
      });
      if (result.status !== "ready") throw Error(result.status);
      const copy = new Uint8Array(result.bytes);
      const source = unzipSync(bytes),
        files = unzipSync(copy);
      expect(strFromU8(files[book])).toBe(
        strFromU8(source[book]).replace(
          "</sheets>",
          '</sheets><calcPr fullCalcOnLoad="1"/>',
        ),
      );
      expect(strFromU8(files[catalog])).toBe(
        strFromU8(source[catalog]).replace(/<\/f><v>\d+<\/v>/g, "</f>"),
      );
      const reopened = await decodeXlsx(copy);
      expect(reopened.activeSheetId).toBe("19");
      expect(reopened.openingIssue).toBeUndefined();
      expect(
        readStoredCell(reopened.workbook.sheets[0], {
          row: 0,
          column: text ? 0 : 1,
        }),
      ).toBe(text ? "Mocha" : 8);
    },
  );

  it(
    "preserves legal " + dialect + " view spellings and permits missing flags",
    async () => {
      for (const bytes of [
        variant(dialect, [catalog, group, ""]),
        variant(
          dialect,
          [book, window, "<workbookView/>"],
          [catalog, flag, '<sheetView workbookViewId="0"/>'],
        ),
        variant(
          dialect,
          [book, window, '<workbookView firstSheet="1" activeTab=" +01 "/>'],
          [
            orders,
            "<sheetData>",
            group.replace('tabSelected="1"', 'tabSelected="false"') +
              "<sheetData>",
          ],
          [
            catalog,
            flag,
            '<sheetView tabSelected="true" workbookViewId="00"/>',
          ],
        ),
      ]) {
        const result = await prepare(bytes);
        expect(result.status).toBe("ready");
        if (result.status !== "ready") throw Error(result.status);
        const updated = unzipSync(new Uint8Array(result.bytes));
        const original = unzipSync(bytes);
        for (const part of [book, orders, catalog]) {
          const view = /<(bookViews|sheetViews)>.*?<\/\1>/;
          expect(strFromU8(updated[part]).match(view)?.[0]).toBe(
            strFromU8(original[part]).match(view)?.[0],
          );
        }
      }
    },
  );
}

const rejected: Substitution[] = [
  [book, views, ""],
  [book, views, views + views],
  [book, window, window + window],
  [book, window, '<workbookView activeTab="1" xWindow="4"/>'],
  [book, window, '<workbookView activeTab="0"/>'],
  [book, window, '<workbookView activeTab="1.0"/>'],
  [book, window, '<workbookView activeTab="2"/>'],
  [book, window, '<workbookView firstSheet="-1" activeTab="1"/>'],
  [book, window, '<workbookView firstSheet="2" activeTab="1"/>'],
  [book, window, '<workbookView firstSheet="0x1" activeTab="1"/>'],
  [orders, "<sheetData>", group + "<sheetData>"],
  [catalog, group, group + group],
  [catalog, group, "<sheetViews/>"],
  [catalog, flag, flag + flag],
  [catalog, flag, "<sheetView/>"],
  [catalog, flag, '<sheetView workbookViewId="1"/>'],
  [catalog, flag, '<sheetView workbookViewId="0" tabSelected="0"/>'],
  [catalog, flag, '<sheetView workbookViewId="0" tabSelected="yes"/>'],
  [catalog, flag, '<sheetView workbookViewId="0" zoomScale="95"/>'],
  [catalog, flag, '<sheetView workbookViewId="0"><pane/></sheetView>'],
  [catalog, group, '<sheetFormatPr defaultRowHeight="14"/>' + group],
];
it.each(rejected)(
  "refuses unreviewed markup in %s replacing %s with %s",
  async (part, from, to) => {
    const result = await prepare(variant("strict", [part, from, to]));
    expect(result).toMatchObject({
      status: "refused",
      reason: expect.stringMatching(/^(workbook|worksheet)$/),
    });
    expect(result).not.toHaveProperty("bytes");
  },
);
