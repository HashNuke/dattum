import {
  createWorkbook,
  visibleSheets,
  type SheetVisibility,
} from "@dattum/core";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { checkHiddenOutput } from "./hidden-output-contract.js";
import { hiddenOutputSample } from "./hidden-output-sample.js";

const book = hiddenOutputSample();
const permission = { source: "new", includeHiddenSheets: true } as const;

for (const mode of ["data-only", "formatted"] as const) {
  for (const dialect of ["strict", "transitional"] as const) {
    it.each([
      [undefined, 1],
      ["13", 3],
    ] as const)(
      "writes " + dialect + " " + mode + " for %s at physical index %i",
      async (id, index) => {
        const bytes = encodeXlsx(
          book,
          mode,
          undefined,
          dialect,
          id,
          permission,
        );
        checkHiddenOutput(bytes, dialect, index, mode);
        await expect(decodeXlsx(bytes)).rejects.toMatchObject({
          code: "unsupported",
        });
        const result = await decodeXlsx(bytes, true);
        expect(result.workbook.sheets.map((s) => s.visibility)).toEqual([
          "hidden",
          undefined,
          "veryHidden",
          undefined,
        ]);
        expect(visibleSheets(result.workbook).map((s) => s.name)).toEqual([
          "Orders",
          "Catalog",
        ]);
        expect(result.workbook.sheets[index].id).toBe(result.activeSheetId);
      },
    );
  }
}

it.each(["61", "99", "removed", ""])(
  "refuses a hidden or unavailable opening target %s",
  (id) => {
    expect(() =>
      encodeXlsx(book, "formatted", undefined, "strict", id, permission),
    ).toThrow(expect.objectContaining({ code: "invalid" }));
  },
);

function sample(states: (SheetVisibility | undefined)[]) {
  return createWorkbook(
    states.map((visibility, i) => ({
      name: i === 0 ? 'Stock & "sales"' : "Sheet " + (i + 1),
      id: "s" + i,
      visibility,
    })),
  );
}

it("keeps a single visible worksheet between two hidden tabs and escapes the first name", async () => {
  const source = sample(["hidden", "visible", "veryHidden"]);
  const bytes = encodeXlsx(
    source,
    "formatted",
    undefined,
    "strict",
    undefined,
    permission,
  );
  const xml = strFromU8(unzipSync(bytes)["xl/workbook.xml"]);
  expect(xml).toContain('name="Stock &amp; &quot;sales&quot;"');
  expect(xml).toContain('firstSheet="1" activeTab="1"');
  const restored = await decodeXlsx(bytes, true);
  expect(restored.workbook.sheets.map((s) => s.name)).toEqual(
    source.sheets.map((s) => s.name),
  );
  expect(visibleSheets(restored.workbook).map((s) => s.name)).toEqual([
    "Sheet 2",
  ]);
});

it("retains the last hidden tab without shifting an earlier explicit target", () => {
  const source = sample([undefined, "visible", "hidden"]);
  const bytes = encodeXlsx(
    source,
    "data-only",
    undefined,
    undefined,
    "s1",
    permission,
  );
  const xml = strFromU8(unzipSync(bytes)["xl/workbook.xml"]);
  expect(xml).toContain('firstSheet="0" activeTab="1"');
  expect(xml.match(/<sheet [^>]+>/g)?.at(-1)).toContain('state="hidden"');
});
it("counts hidden tabs toward the 128-worksheet limit", async () => {
  const states = Array<SheetVisibility>(127).fill("hidden");
  const source = sample([...states, "visible"]);
  const bytes = encodeXlsx(
    source,
    "data-only",
    undefined,
    "strict",
    undefined,
    permission,
  );
  const xml = strFromU8(unzipSync(bytes)["xl/workbook.xml"]);
  expect(xml).toContain('firstSheet="127" activeTab="127"');
  expect(xml.match(/state="hidden"/g)).toHaveLength(127);
  expect(() =>
    encodeXlsx(
      sample([...states, "visible", "hidden"]),
      "data-only",
      undefined,
      "strict",
      undefined,
      permission,
    ),
  ).toThrow(expect.objectContaining({ name: "XlsxError" }));
});

it.each([null, false, "Hidden", "", " veryHidden", "hidden "])(
  "rejects unrecognized states %j even when authorized",
  (value) => {
    const [a, ...others] = book.sheets;
    expect(() =>
      encodeXlsx(
        {
          ...book,
          sheets: [{ ...a, visibility: value as SheetVisibility }, ...others],
        },
        "data-only",
        undefined,
        "strict",
        undefined,
        permission,
      ),
    ).toThrow(expect.objectContaining({ name: "XlsxError" }));
  },
);

it("requires a visible tab and an explicit new source", () => {
  const [a, , c] = book.sheets;
  for (const [input, access] of [
    [{ ...book, sheets: [a, c] }, permission],
    [book, { includeHiddenSheets: true }],
    [{ ...book, sourceHiddenSheets: { hidden: 1, veryHidden: 1 } }, permission],
  ] as const) {
    expect(() =>
      encodeXlsx(input, "formatted", undefined, "strict", undefined, access),
    ).toThrow(expect.objectContaining({ name: "XlsxError" }));
  }
});
