import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { tableSample } from "./table-sample.js";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  visibleSheets,
  readStoredCell,
  parseAddress,
} from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";
import { preservedXlsx } from "./src/preserve-output.js";

const fixture = (name: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const original = fixture("hidden-strict");
const main = "xl/workbook.xml";
const first = "xl/worksheets/sheet1.xml";
const last = "xl/worksheets/sheet4.xml";
type Edit = readonly [string, string | RegExp, string];
function edit(bytes: Uint8Array, ...edits: Edit[]) {
  const parts = unzipSync(bytes);
  for (const [path, needle, replacement] of edits) {
    const text = strFromU8(parts[path]);
    const updated = text.replace(needle, replacement);
    expect(updated).not.toBe(text);
    parts[path] = strToU8(updated);
  }
  return zipSync(parts, { mtime: new Date(2000, 0, 1) });
}
const read = (...changes: Edit[]) =>
  decodeXlsx(edit(original, ...changes), true);
const omitSelected: Edit = [last, 'tabSelected="1"', ""];
const hiddenLast: Edit = [main, 'state="visible"', 'state="hidden"'];
const hideOrders: Edit = [
  main,
  'r:id="source"',
  'r:id="source" state="veryHidden"',
];

for (const dialect of ["strict", "transitional"]) {
  it.each(["hidden", "hidden-links"])(
    "restores %s in " + dialect + " in file order with cached formulas only",
    async (name) => {
      const result = await decodeXlsx(fixture(name + "-" + dialect), true);
      const { workbook } = result;
      expect(result.activeSheetId).toBe("13");
      expect(result).not.toHaveProperty("openingIssue");
      expect(workbook.sheets.map((s) => [s.id, s.name, s.visibility])).toEqual([
        ["61", "Rates", "hidden"],
        ["7", "Orders", undefined],
        ["99", "Internal", "veryHidden"],
        ["13", "Catalog", undefined],
      ]);
      expect(visibleSheets(workbook).map((s) => s.id)).toEqual(["7", "13"]);
      expect(result.blocked.join()).toContain("2 hidden worksheets");
      expect([...result.warnings, ...result.blocked].join()).not.toMatch(
        /Rates|Internal|sheet1\.xml|margin/,
      );
      const linked = name === "hidden-links";
      expect(
        workbook.sheets.map((s) => readStoredCell(s, parseAddress("C2"))),
      ).toEqual(
        (linked
          ? [
              ["Orders!B2*2", 10],
              ["Internal!B2+B2", 12],
              ["B2*2", 14],
              ["Rates!C2+B2", 21],
            ]
          : [
              ["B2*2", 6],
              ["B2*2", 10],
              ["B2*2", 14],
              ["B2*2", 22],
            ]
        ).map(([formula, cached]) => ({ formula, cached })),
      );
      const editor = createWorkbookEditor(workbook);
      const p = createWorkbookPresenter(editor);
      try {
        p.activate("13");
        p.select(parseAddress("C2"));
        expect(p.getSnapshot()).toMatchObject({
          cacheStatus: "unverified",
          readOnly: true,
        });
        p.activate("7");
        p.select(parseAddress("B2"));
        p.draft("8");
        expect(p.commit()).toBe(true);
        p.activate("13");
        p.select(parseAddress("C2"));
        expect(p.getSnapshot()).toMatchObject({
          cacheStatus: "stale",
          readOnly: true,
        });
        expect(
          readStoredCell(editor.getWorkbook().sheets[3], parseAddress("C2")),
        ).toEqual(readStoredCell(workbook.sheets[3], parseAddress("C2")));
        p.undo();
        expect(p.getSnapshot().sheetId).toBe("13");
        expect(
          readStoredCell(editor.getWorkbook().sheets[1], parseAddress("B2")),
        ).toBe(5);
      } finally {
        p.dispose();
      }
    },
  );
}
it("reads the independent Calc file with an ordinary hidden tab", async () => {
  const result = await decodeXlsx(fixture("hidden-calc"), true);
  expect(result.workbook.sheets.map((s) => s.visibility)).toEqual([
    "hidden",
    undefined,
    undefined,
  ]);
  expect(result.activeSheetId).toBe("3");
  expect(result.blocked.join()).toMatch(/1 hidden worksheet\b/);
});
it.each(["0", "2", "3"])(
  "resolves hidden activeTab %s to the implicit first visible tab",
  async (index) => {
    const change: Edit[] =
      index === "3"
        ? [hiddenLast]
        : [[main, 'activeTab="3"', 'activeTab="' + index + '"']];
    const result = await read(...change, omitSelected);
    expect(result.openingIssue).toBe("hidden");
    expect(result).not.toHaveProperty("activeSheetId");
    expect(result.warnings.join()).toMatch(/hidden.*first visible/i);
    expect(result.warnings.join()).not.toMatch(/Rates|Internal|Catalog/);
    expect(visibleSheets(result.workbook)[0].id).toBe("7");
  },
);
it("distinguishes an omitted position from a bad one, including an unrelated window", async () => {
  const other: Edit = [last, 'workbookViewId="0"', 'workbookViewId="1"'];
  const implicit = await read([main, ' activeTab="3"', ""], other);
  expect(implicit).not.toHaveProperty("activeSheetId");
  expect(implicit).not.toHaveProperty("openingIssue");
  const invalid = await read(
    [main, 'activeTab="3"', 'activeTab="4294967296"'],
    other,
  );
  expect(invalid.openingIssue).toBe("invalid");
  expect(invalid.warnings.join()).toContain("first visible");
  expect(invalid).not.toHaveProperty("activeSheetId");
});
it("preserves independent diagnostics after resolving a hidden target", async () => {
  const result = await read([
    main,
    'activeTab="3"/>',
    'activeTab="0"/><workbookView activeTab="3"/>',
  ]);
  expect(result.openingIssue).toBe("hidden");
  expect(result.warnings.join()).toMatch(/first workbook window/);
  expect(result.warnings.join()).toMatch(/Only the opening sheet/);
});
it("rejects all hidden tabs even when an opening view is present", async () => {
  await expect(read(hiddenLast, hideOrders)).rejects.toMatchObject({
    code: "corrupt",
  });
});
it.each(["", "hidden ", "HIDDEN", "veryhidden", " visible", "other"])(
  "rejects a non-enumerated state %j",
  async (token) => {
    await expect(
      read([main, 'state="hidden"', 'state="' + token + '"']),
    ).rejects.toMatchObject({ code: "unsupported" });
  },
);
it("does not mistake an unsupported sheet type for a workbook with no visible worksheet", async () => {
  await expect(
    read(hiddenLast, hideOrders, [
      "xl/_rels/workbook.xml.rels",
      '/worksheet"',
      '/chartsheet"',
    ]),
  ).rejects.toMatchObject({
    code: "unsupported",
    message: expect.stringMatching(/sheet type/i),
  });
});
it.each([
  [main, "<bookViews>", '<workbookProtection lockStructure="1"/><bookViews>'],
  [first, "</worksheet>", '<sheetProtection sheet="1"/></worksheet>'],
  [last, "</worksheet>", '<sheetProtection sheet="1"/></worksheet>'],
] as const)(
  "refuses protected structures on hidden import %#",
  async (path, from, to) => {
    await expect(read([path, from, to])).rejects.toMatchObject({
      code: "protected",
    });
  },
);
it.each([
  [main, "<workbookView ", '<workbookView visibility="hidden" '],
  [first, '<row r="1"', '<row hidden="1" r="1"'],
  [
    last,
    "<sheetData>",
    '<cols><col min="1" max="1" hidden="1"/></cols><sheetData>',
  ],
] as const)(
  "keeps hidden windows, rows and columns unsupported %#",
  async (path, from, to) => {
    await expect(read([path, from, to])).rejects.toMatchObject({
      code: "unsupported",
    });
  },
);
it("counts hidden sheets towards the 128 sheet limit and resolves the last physical tab", async () => {
  const source = encodeXlsx(
    createWorkbook(
      Array.from({ length: 128 }, (_, i) => ({
        id: "id" + i,
        name: "Tab" + i,
      })),
    ),
    "data-only",
  );
  const data = edit(
    source,
    [
      main,
      "<sheets>",
      '<bookViews><workbookView activeTab="127"/></bookViews><sheets>',
    ],
    [main, /<sheet name="Tab(?!127")/g, '<sheet state="hidden" name="Tab'],
  );
  const result = await decodeXlsx(data, true);
  expect(result.workbook.sheets).toHaveLength(128);
  expect(visibleSheets(result.workbook).map((s) => s.name)).toEqual(["Tab127"]);
  expect(result.activeSheetId).toBe(result.workbook.sheets[127].id);
  expect(result.blocked.join()).toContain("127 hidden worksheets");
  await expect(
    decodeXlsx(
      edit(data, [
        main,
        "</sheets>",
        '<sheet name="Excess" state="hidden"/></sheets>',
      ]),
      true,
    ),
  ).rejects.toMatchObject({ code: "limit" });
});
it.each(["Sales", "Summary"])(
  "retains stored values but skips native pivot reconstruction if %s is hidden",
  async (name) => {
    const result = await decodeXlsx(
      edit(fixture("pivot-strict"), [
        main,
        '<sheet name="' + name + '"',
        '<sheet state="hidden" name="' + name + '"',
      ]),
      true,
    );
    expect(result.pivot).toBeUndefined();
    expect(result.blocked.join()).toMatch(/Pivot/);
    expect(result.warnings.join()).toMatch(/Only worksheet values/);
    expect(readStoredCell(result.workbook.sheets[1], parseAddress("D5"))).toBe(
      40.5,
    );
    expect(
      result.workbook.sheets.find((s) => s.name === name)?.visibility,
    ).toBe("hidden");
  },
);
it("refuses a reviewed copy even if the caller flattened the source before submitting it", async () => {
  const { workbook } = await decodeXlsx(original, true);
  const flattened = {
    ...workbook,
    sheets: workbook.sheets.map((s) => ({ ...s, visibility: undefined })),
  };
  await expect(preservedXlsx(original, flattened)).rejects.toMatchObject({
    code: "unsupported",
  });
});

it.each(["strict", "transitional"] as const)(
  "keeps both %s tables even if the source of a calculated field is hidden",
  async (dialect) => {
    const file = encodeXlsx(tableSample(), "formatted", undefined, dialect);
    const result = await decodeXlsx(
      edit(file, [
        main,
        '<sheet name="Sales"',
        '<sheet state="veryHidden" name="Sales"',
      ]),
      true,
    );
    const [sales, stock] = result.workbook.sheets;
    expect(visibleSheets(result.workbook)).toEqual([stock]);
    expect(result.workbook.tables).toMatchObject([
      { name: "SalesData", sheetId: sales.id, product: { field: "Amount" } },
      { name: "Inventory", sheetId: stock.id },
    ]);
    expect(result.blocked.join()).toContain("tables");
  },
);

it("resolves only sheet state in the effective markup", async () => {
  const tag = '<sheet name="Rates" sheetId="61" r:id="tax" state="hidden"/>';
  const result = await read([
    main,
    tag,
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:unknown"><mc:Choice Requires="u">' +
      tag.replace('state="hidden"', 'state="later"') +
      "</mc:Choice><mc:Fallback>" +
      tag +
      "</mc:Fallback></mc:AlternateContent>",
  ]);
  expect(result.workbook.sheets[0].visibility).toBe("hidden");
  expect(result.blocked.join()).toContain("2 hidden worksheets");
  expect(result.compatibility?.parts[0]?.fallbacks).toBe(1);
});

it.each(["", "0", "false", " false "])(
  "does not mistake an inactive lock %j for protection",
  async (value) => {
    const wb = value
      ? ' lockStructure="' + value + '" lockWindows="0" lockRevision="false"'
      : "";
    const sh = value ? ' sheet="' + value + '"' : "";
    const result = await read(
      [main, "<bookViews>", "<workbookProtection" + wb + "/><bookViews>"],
      [first, "</worksheet>", "<sheetProtection" + sh + "/></worksheet>"],
    );
    expect(result.activeSheetId).toBe("13");
  },
);
it.each([
  'lockStructure=" true "',
  'lockWindows="1"',
  'lockRevision="1"',
  'lockStructure="invalid"',
])("does not opt into an active or unknown lock %s", async (attr) => {
  await expect(
    read([
      main,
      "<bookViews>",
      "<workbookProtection " + attr + "/><bookViews>",
    ]),
  ).rejects.toMatchObject({ code: "protected" });
});

it.each([" true ", " 1 ", "&#x9;true&#xD;", "invalid"])(
  "never reveals a hidden row when the flag is %j",
  async (value) => {
    const row = read([
      "xl/worksheets/sheet2.xml",
      '<row r="2"',
      '<row hidden="' + value + '" r="2"',
    ]);
    await expect(row).rejects.toMatchObject({ code: "unsupported" });
  },
);
it.each([" true ", " 1 ", "&#x9;true&#xD;", "invalid"])(
  "never reveals a hidden column when the flag is %j",
  async (value) => {
    const column = read([
      last,
      "<sheetData>",
      '<cols><col min="1" max="1" hidden="' + value + '"/></cols><sheetData>',
    ]);
    await expect(column).rejects.toMatchObject({ code: "unsupported" });
  },
);
it("recognizes visible row and column defaults with XML whitespace", async () => {
  const result = await read(
    [first, '<row r="1"', '<row hidden=" 0 " r="1"'],
    [
      last,
      "<sheetData>",
      '<cols><col min="1" max="1" hidden="&#x9;false&#xD;"/></cols><sheetData>',
    ],
  );
  expect(result.activeSheetId).toBe("13");
});

it.each(["hidden-strict", "hidden-transitional", "hidden-calc"])(
  "remembers original counts from %s separately from editable visibility",
  async (name) => {
    const { workbook } = await decodeXlsx(fixture(name), true);
    expect(workbook.sourceHiddenSheets).toStrictEqual({
      hidden: 1,
      veryHidden: name === "hidden-calc" ? 0 : 1,
    });
    expect(Object.isFrozen(workbook.sourceHiddenSheets)).toBe(true);
    const allVisible = {
      ...workbook,
      sheets: workbook.sheets.map((sheet) => ({
        ...sheet,
        visibility: "visible" as const,
      })),
    };
    const copy = createWorkbookEditor(
      structuredClone(allVisible),
    ).getWorkbook();
    expect(copy.sourceHiddenSheets).toStrictEqual(workbook.sourceHiddenSheets);
    expect(() => encodeXlsx(copy)).toThrow();
  },
);
