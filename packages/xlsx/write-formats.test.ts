import { it, expect } from "vitest";
import { unzipSync, strFromU8 } from "fflate";
import {
  createWorkbook,
  numberFormatAt,
  storedCells,
  type NumberFormatCode,
} from "@dattam/core";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { exportXlsx } from "./src/index.js";
const codes: NumberFormatCode[] = [
  "0.0%",
  '"$"#,##0.00',
  "yyyy-mm-dd",
  "hh:mm:ss",
  "0.00",
];
function sample(system: 1900 | 1904) {
  return createWorkbook(
    [
      {
        id: "s",
        name: "Sales",
        cells: [0.125, 1234.5, system === 1900 ? 45352 : 43890, 0.5, 45.25].map(
          (value, column) => ({ row: 0, column, value }),
        ),
      },
    ],
    system,
    codes.map((code, column) => ({
      sheetId: "s",
      row: 0,
      column,
      rows: 2,
      columns: 1,
      code,
    })),
  );
}
it.each([1900, 1904] as const)(
  "reopens explicit formatted %s copies including styled blanks",
  async (system) => {
    const book = sample(system),
      bytes = encodeXlsx(book, "formatted"),
      parts = unzipSync(bytes);
    expect(parts["xl/styles.xml"]).toBeDefined();
    expect(strFromU8(parts["xl/worksheets/sheet1.xml"])).toContain(
      'r="E2" s="5"',
    );
    const { workbook: b } = await decodeXlsx(bytes);
    expect(b.dateSystem).toBe(system);
    expect([...storedCells(b.sheets[0])]).toEqual([
      ...storedCells(book.sheets[0]),
    ]);
    for (const row of [0, 1])
      expect(
        codes.map((_, column) =>
          numberFormatAt(b, { sheetId: "1", row, column }),
        ),
      ).toEqual(codes);
    expect(unzipSync(encodeXlsx(book))["xl/styles.xml"]).toBeUndefined();
  },
);
it("blocks large expansions, unsupported codes and imported sources", async () => {
  const b = sample(1900),
    r = b.formats![0];
  expect(() =>
    encodeXlsx({ ...b, formats: [{ ...r, rows: 1048576 }] }, "formatted"),
  ).toThrow(/limit/);
  expect(() =>
    encodeXlsx(
      { ...b, formats: [{ ...r, code: "invalid" as "0%" }] },
      "formatted",
    ),
  ).toThrow(/format/);
  await expect(
    exportXlsx(b, {
      mode: "formatted",
      source: "import" as "new",
      blocked: [],
    }),
  ).rejects.toMatchObject({ code: "invalid" });
  await expect(
    exportXlsx(b, {
      mode: "formatted",
      source: "new",
      blocked: [],
      signal: AbortSignal.abort(),
    }),
  ).rejects.toMatchObject({ code: "cancelled" });
});
it("takes a single snapshot of authoring options and bounds horizontal expansion", async () => {
  const b = sample(1900);
  expect(() =>
    encodeXlsx(
      { ...b, formats: [{ ...b.formats![0], columns: 1025 }] },
      "formatted",
    ),
  ).toThrow(/run limit/);
  let reads = 0;
  const options = {
    get mode() {
      reads++;
      return "data-only" as const;
    },
    blocked: [],
    signal: AbortSignal.abort(),
  };
  await expect(exportXlsx(b, options)).rejects.toMatchObject({
    code: "cancelled",
  });
  expect(reads).toBe(1);
});
it("refuses to silently omit visual style metadata", () => {
  const b = sample(1900);
  expect(() =>
    encodeXlsx(
      {
        ...b,
        formats: [
          {
            sheetId: "s",
            column: 0,
            row: 0,
            rows: 1,
            columns: 1,
            appearance: { bold: true },
          },
        ],
      },
      "formatted",
    ),
  ).toThrow(/appearance/);
});
