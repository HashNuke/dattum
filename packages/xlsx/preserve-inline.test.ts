import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const sheet = "xl/worksheets/sheet1.xml",
  book = "xl/workbook.xml";
const first = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const input = (name = "dialect-strict") =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
async function edit(
  bytes: Uint8Array<ArrayBuffer>,
  value: string | number,
  amount = 5,
) {
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  const sheetId = workbook.sheets[0].id;
  if (typeof value === "number") {
    // A directly constructed host snapshot can change types that the UI locks.
    const copy = structuredClone(workbook);
    Object.assign(copy.sheets[0].blocks[0][1], { 0: value });
    return preservedXlsx(bytes, copy);
  }
  editor.apply(0, [
    { sheetId, row: 1, column: 0, value },
    { sheetId, row: 0, column: 1, value: amount },
  ]);
  return preservedXlsx(bytes, editor.getWorkbook());
}
function alter(markup: string) {
  const parts = unzipSync(input());
  parts[sheet] = strToU8(
    strFromU8(parts[sheet]).replace("<t>" + first + "</t>", markup),
  );
  return zipSync(parts, { mtime: new Date(2000, 0, 1) });
}

it.each([
  "dialect-strict",
  "dialect-transitional",
  "metadata-strict",
  "metadata-transitional",
])(
  "keeps all other text, style and metadata while editing inline text in %s",
  async (name) => {
    const bytes = input(name),
      before = bytes.slice();
    const result = await edit(bytes, "Café & <Tea> 🫖", 8);
    expect(result).toMatchObject({
      status: "ready",
      changedCells: 2,
      editedSheets: 1,
      removedCaches: 1,
      changedParts: 2,
      retainedParts: 5,
    });
    if (result.status !== "ready") throw Error(result.status);
    const after = new Uint8Array(result.bytes);
    const expected = unzipSync(before);
    expected[sheet] = strToU8(
      strFromU8(expected[sheet])
        .replace("<v>5</v>", "<v>8</v>")
        .replace("</f><v>10</v>", "</f>")
        .replace("<t>" + first + "</t>", "<t>Café &amp; &lt;Tea&gt; 🫖</t>"),
    );
    expected[book] = strToU8(
      strFromU8(expected[book]).replace(
        "</sheets>",
        '</sheets><calcPr fullCalcOnLoad="1"/>',
      ),
    );
    expect(unzipSync(after)).toEqual(expected);
    expect(bytes).toEqual(before);
    const again = await edit(after, "Coffee", 8);
    expect(again).toMatchObject({
      status: "ready",
      changedCells: 1,
      removedCaches: 0,
      changedParts: 1,
    });
  },
);
it.each([
  ["=1+1", "=1+1"],
  ["one\ntwo", "one&#10;two"],
  ["x_x1234_x1234_", "x_x005F_x1234_x005F_x1234_"],
  ["_x0041_", "_x005F_x0041_"],
  ["_X0041_", "_x005F_X0041_"],
  ["_x005F_", "_x005F_x005F_"],
  ["]]>", "]]&gt;"],
  ['"quoted" & é é', "&quot;quoted&quot; &amp; é é"],
] as const)("reopens literal %j as text", async (value, escaped) => {
  const bytes = alter(
    '<s:t xmlns:s="' + first + '">Caf&#233; &amp; _x005F_x0041_</s:t>',
  );
  const result = await edit(bytes, value);
  expect(result.status).toBe("ready");
  if (result.status !== "ready") throw Error(result.status);
  const after = new Uint8Array(result.bytes);
  expect(strFromU8(unzipSync(after)[sheet])).toContain(
    ">" + escaped + "</s:t>",
  );
  const { workbook } = await decodeXlsx(after);
  expect(readStoredCell(workbook.sheets[0], { row: 1, column: 0 })).toBe(value);
});
it.each([
  "<t>a<!--private-->b</t>",
  "<t><![CDATA[Coffee]]></t>",
  "<t>&#65;<!--tail--></t>",
])("refuses to remove markup inside edited text %s", async (node) => {
  const bytes = alter(node);
  const result = await edit(bytes, "Tea", 8);
  expect(result.status).toBe("refused");
  expect(result).not.toHaveProperty("bytes");
});
it("checks the decoded length before XML escaping", async () => {
  const value = "&".repeat(32767);
  const result = await edit(input(), value);
  expect(result.status).toBe("ready");
  if (result.status !== "ready") throw Error(result.status);
  expect(strFromU8(unzipSync(new Uint8Array(result.bytes))[sheet])).toContain(
    "<t>" + "&amp;".repeat(value.length) + "</t>",
  );
});

it.each([
  ["\u0085Tea", "character"],
  ["Tea\u0085", "character"],
  ["Te\u007fa", "character"],
  ["Te\u009fa", "character"],
  [" Tea", "edgeSpace"],
  ["Tea ", "edgeSpace"],
  ["a\rb", "character"],
  ["a\tb", "character"],
  ["a\u0001b", "character"],
  ["unsafe\ud800", "character"],
  ["unsafe\uffff", "character"],
  [10, "type"],
  ["", "empty"],
  ["x".repeat(32768), "length"],
] as const)(
  "returns only the position and problem of a refused text edit %#",
  async (value, kind) => {
    const result = await edit(input(), value, 8);
    expect(result).toEqual({
      status: "refused",
      reason: "edit",
      textIssue: { sheetIndex: 0, row: 1, column: 0, kind },
    });
  },
);
it("changes shared and inline cells without mixing their storage", async () => {
  const bytes = input();
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  editor.apply(0, [
    { sheetId: workbook.sheets[0].id, row: 0, column: 0, value: "Tea" },
    { sheetId: workbook.sheets[0].id, row: 1, column: 0, value: "Coffee" },
  ]);
  expect(await preservedXlsx(bytes, editor.getWorkbook())).toMatchObject({
    status: "ready",
    changedCells: 2,
    sharedStrings: { entries: 1, reindexedCells: 0, tableChanged: true },
  });
});
