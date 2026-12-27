import { createHash } from "node:crypto";
import { strFromU8, unzipSync } from "fflate";
import { expect, it, vi } from "vitest";
import { createWorkbook } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";
import { writerSample } from "./writer-sample.js";

const book = writerSample(1904);
// Control archives captured at 34e1ef3 before the view option existed.
// Use a fixed local time because ZIP stores DOS local timestamps.
it.each([
  [
    "data-only",
    "strict",
    "0fa2e32e1bea1ccac5c31536c1ba6713798c18425d74af9f09f2d37c320fdfa0",
  ],
  [
    "data-only",
    "transitional",
    "773c73371ae8a4729b411c55c40e68c366debf8541020eef22e7b9694b06d15a",
  ],
  [
    "formatted",
    "strict",
    "4cbc781bf0a0c8bc73de25d60dbec065c0e5f4806909ad21021178a3890684bc",
  ],
  [
    "formatted",
    "transitional",
    "b1db75482d36f89ece1300998d61d337c4a5bebcceb62d30ee4080e4b1095333",
  ],
] as const)(
  "keeps %s %s archives unchanged with no tab preference",
  (mode, dialect, hash) => {
    const clock = vi
      .spyOn(Date, "now")
      .mockReturnValue(new Date(2026, 0, 1, 1, 2, 4).getTime());
    try {
      const bytes = encodeXlsx(book, mode, undefined, dialect);
      expect(createHash("sha256").update(bytes).digest("hex")).toBe(hash);
      expect(
        encodeXlsx(book, mode, undefined, dialect, undefined, {
          includeSheetDimensions: false,
        }),
      ).toEqual(bytes);
      expect(encodeXlsx(book, mode, undefined, dialect, undefined)).toEqual(
        bytes,
      );
    } finally {
      clock.mockRestore();
    }
  },
);

for (const mode of ["data-only", "formatted"] as const) {
  for (const dialect of ["strict", "transitional"] as const) {
    it.each([0, 1])(
      "selects only position %i in " + dialect + " " + mode,
      async (pos) => {
        const bytes = encodeXlsx(
          book,
          mode,
          undefined,
          dialect,
          book.sheets[pos].id,
        );
        const parts = unzipSync(bytes);
        const xml = strFromU8(parts["xl/workbook.xml"]);
        expect(xml).toContain(
          '<bookViews><workbookView activeTab="' +
            pos +
            '"/></bookViews><sheets>',
        );
        for (let i = 0; i < 2; i++) {
          const sheet = strFromU8(
            parts["xl/worksheets/sheet" + (i + 1) + ".xml"],
          );
          if (i === pos) {
            expect(sheet).toContain(
              '<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>',
            );
            expect(sheet.indexOf("<sheetViews>")).toBeLessThan(
              sheet.indexOf("<sheetData>"),
            );
          } else expect(sheet).not.toContain("tabSelected");
        }
        const result = await decodeXlsx(bytes);
        expect(result.activeSheetId).toBe(result.workbook.sheets[pos].id);
        expect(result.openingIssue).toBeUndefined();
        expect(result.workbook.sheets.map((s) => s.name)).toEqual(
          book.sheets.map((s) => s.name),
        );
      },
    );
  }
}

it.each(["", "missing", "Other", "TWO", null, 0, false, {}, ["two"]])(
  "rejects a missing, invalid or mismatched tab ID %#",
  (value) => {
    expect(() =>
      encodeXlsx(book, "formatted", undefined, "strict", value as string),
    ).toThrow(expect.objectContaining({ code: "invalid" }));
  },
);
it("fails an ambiguous target and resolves by identity even when order changes", () => {
  const [a, b] = book.sheets;
  expect(() =>
    encodeXlsx(
      { ...book, sheets: [a, b, b] },
      "data-only",
      undefined,
      undefined,
      b.id,
    ),
  ).toThrow(expect.objectContaining({ code: "invalid" }));
  const reordered = createWorkbook([b, a]);
  const parts = unzipSync(
    encodeXlsx(reordered, "formatted", undefined, undefined, b.id),
  );
  expect(strFromU8(parts["xl/workbook.xml"])).toContain('activeTab="0"');
});
