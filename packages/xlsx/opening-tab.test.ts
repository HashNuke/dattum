import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbook } from "@dattum/core";
import { describe, expect, it } from "vitest";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";

const fixtures = (name: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const book = "xl/workbook.xml";
const tab = (n: string) => '<workbookView activeTab="' + n + '"/>';
const view = (tag: string) => "<bookViews>" + tag + "</bookViews>";
const choose = (n: string) => view(tab(n));
const selected =
  '<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>';

function read(
  views: string,
  first = "",
  second = "",
  bytes = fixtures("labels-strict"),
) {
  const parts = unzipSync(bytes);
  parts[book] = strToU8(
    strFromU8(parts[book]).replace("<sheets>", views + "<sheets>"),
  );
  for (const [i, xml] of [first, second].entries()) {
    const path = "xl/worksheets/sheet" + (i + 1) + ".xml";
    if (xml)
      parts[path] = strToU8(
        strFromU8(parts[path]).replace("<sheetData>", xml + "<sheetData>"),
      );
  }
  return decodeXlsx(zipSync(parts, { mtime: new Date(2000, 0, 1) }));
}

describe("opening tab", () => {
  it.each(["strict", "transitional", "calc"])(
    "returns the imported ID for the saved tab in %s",
    async (dialect) => {
      const result = await decodeXlsx(fixtures("opening-" + dialect));
      const [orders, catalog] = result.workbook.sheets;
      expect(orders.name).toBe("Orders");
      expect(catalog.name).toBe("Catalog");
      expect(result.activeSheetId).toBe(catalog.id);
      expect(result.openingIssue).toBeUndefined();
      expect(result.workbook.revision).toBe(0);
    },
  );
  it.each(["", view('<workbookView firstSheet="1"/>')])(
    "keeps the first tab implicit when no activeTab is supplied %#",
    async (xml) => {
      const result = await read(xml);
      expect(result).not.toHaveProperty("activeSheetId");
      expect(result).not.toHaveProperty("openingIssue");
    },
  );
  it.each([
    ["0", "1"],
    ["1", "2"],
    [" +001 ", "2"],
    ["-0", "1"],
  ])("resolves %s in workbook order", async (raw, id) => {
    const result = await read(choose(raw));
    expect(result.activeSheetId).toBe(id);
    expect(result.openingIssue).toBeUndefined();
  });
  it("finds the last sheet of a 128-sheet document", async () => {
    const source = createWorkbook(
      Array.from({ length: 128 }, (_, i) => ({
        id: "id" + i,
        name: "Sheet " + i,
      })),
    );
    const result = await read(
      choose("127"),
      "",
      "",
      encodeXlsx(source, "data-only"),
    );
    expect(result.activeSheetId).toBe(result.workbook.sheets[127].id);
  });
  it.each([
    "",
    "   ",
    "-1",
    "+",
    "1.0",
    "1e0",
    "0x1",
    "１",
    "2",
    "4294967295",
    "4294967296",
    "secret-name",
    "&#160;1",
    "0".repeat(512) + "2",
  ])("recovers an invalid position without echoing input %#", async (raw) => {
    const result = await read(choose(raw));
    expect(result.activeSheetId).toBeUndefined();
    expect(result.openingIssue).toBe("invalid");
    expect(result.warnings).toContain(
      "The saved opening tab is invalid. The first sheet opens instead.",
    );
    expect(result.warnings.join()).not.toContain("secret-name");
    expect(result.blocked).toEqual([]);
  });
  it.each([view(""), choose("1") + choose("0"), view("") + choose("1")])(
    "does not guess at broken view containers %#",
    async (xml) => {
      const result = await read(xml);
      expect(result.activeSheetId).toBeUndefined();
      expect(result.openingIssue).toBe("invalid");
    },
  );
  it("uses the first window without conflating the selected tabs in separate windows", async () => {
    const result = await read(
      view(tab("1") + tab("0")),
      selected.replace('Id="0"', 'Id="1"'),
      selected,
    );
    expect(result.activeSheetId).toBe("2");
    expect(result.openingIssue).toBe("multiple");
    expect(result.warnings).toContain(
      "Only the first workbook window is shown.",
    );
  });
  it.each([
    [selected, selected],
    [selected, ""],
    ["", selected.replace('Selected="1"', 'Selected="0"')],
  ])(
    "lets the workbook position win over conflicting or grouped selection %#",
    async (a, b) => {
      const result = await read(choose("1"), a, b);
      expect(result.activeSheetId).toBe("2");
      expect(result.openingIssue).toBe("selection");
      expect(result.warnings).toContain(
        "Only the opening sheet is selected. Edits affect one sheet at a time.",
      );
    },
  );
  it("uses only the last worksheet view for the same window, even if it omits tabSelected", async () => {
    const replacement = selected.replace(
      "</sheetViews>",
      '<sheetView workbookViewId="0"/></sheetViews>',
    );
    const result = await read(choose("1"), replacement, selected);
    expect(result.activeSheetId).toBe("2");
    expect(result.openingIssue).toBeUndefined();
    const other = await read(
      choose("1"),
      replacement.replace('Id="0"/></sheetViews>', 'Id="1"/></sheetViews>'),
      selected,
    );
    expect(other.openingIssue).toBe("selection");
  });
  it("reports all applicable limitations while exposing a single primary issue", async () => {
    const result = await read(view(tab("1") + tab("0")), selected, selected);
    expect(result.openingIssue).toBe("multiple");
    expect(result.warnings).toEqual(
      expect.arrayContaining([
        "Only the first workbook window is shown.",
        "Only the opening sheet is selected. Edits affect one sheet at a time.",
      ]),
    );
    const fallback = await read(view(tab("12") + tab("1")), selected, selected);
    expect(fallback.openingIssue).toBe("invalid");
    expect(fallback.warnings).toEqual(
      expect.arrayContaining([
        "The saved opening tab is invalid. The first sheet opens instead.",
        "Only the first workbook window is shown.",
        "Only the opening sheet is selected. Edits affect one sheet at a time.",
      ]),
    );
  });
  it.each(["hidden", "veryHidden", "other"])(
    "does not expose a %s workbook window",
    async (visibility) => {
      await expect(
        read(view('<workbookView visibility="' + visibility + '"/>')),
      ).rejects.toMatchObject({ code: "unsupported" });
    },
  );
  it("uses only the effective workbook view with prefixed elements", async () => {
    const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const ns = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    const result = await read(
      '<mc:AlternateContent xmlns:mc="' +
        mc +
        '" xmlns:x="' +
        ns +
        '" xmlns:u="urn:unknown"><mc:Choice Requires="u">' +
        choose("0") +
        '</mc:Choice><mc:Fallback><x:bookViews><x:workbookView activeTab="1"/></x:bookViews></mc:Fallback></mc:AlternateContent>',
    );
    expect(result.activeSheetId).toBe("2");
    expect(result.openingIssue).toBeUndefined();
    expect(result.blocked.length).toBeGreaterThan(0);
  });
});
