import { it, expect } from "vitest";
import { unzipSync, strFromU8 } from "fflate";
import {
  createWorkbook,
  createSpreadsheet,
  numberFormatAt,
  storedCells,
  type NumberFormatCode,
} from "@dattum/core";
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
  // A near-full rectangle still needs explicit cells. Full columns use a sparse default.
  expect(() =>
    encodeXlsx({ ...b, formats: [{ ...r, rows: 1048575 }] }, "formatted"),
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
it("writes combined shared XF records, styled blanks, stored widths and merges", async () => {
  const e = createSpreadsheet({ workbook: sample(1900) });
  e.applyFormats(0, [
    {
      sheetId: "s",
      column: 0,
      row: 0,
      rows: 3,
      columns: 1,
      appearance: {
        fontFamily: "Times New Roman",
        fontSize: 18,
        bold: true,
        italic: true,
        underline: true,
        color: "#123456",
        fill: "#FAFAFA",
        border: "#CCCCCC",
        align: "center",
        wrap: true,
      },
    },
  ]);
  e.applyLayout(1, [
    { kind: "width", column: 0, pixels: 210, sheetId: "s" },
    { kind: "merge", sheetId: "s", column: 1, row: 2, rows: 2, columns: 2 },
  ]);
  const bytes = encodeXlsx(e.getWorkbook(), "formatted"),
    parts = unzipSync(bytes);
  const sheet = strFromU8(parts["xl/worksheets/sheet1.xml"]),
    styles = strFromU8(parts["xl/styles.xml"]);
  const xf = sheet.match(/r="A1" s="(\d+)"/)?.[1];
  expect(xf).toBeTruthy();
  expect(sheet).toContain('r="A2" s="' + xf + '"');
  expect(sheet).toContain('r="A3" s="');
  expect(sheet).toContain('ref="B3:C4"');
  expect(sheet).toContain('width="30"');
  for (const item of [
    '<font><b/><i/><u/><sz val="18"/><color rgb="FF123456"/><name val="Times New Roman"/></font>',
    '<sz val="11"/><name val="Calibri"/>',
    "<b/>",
    "<i/>",
    "<u/>",
    'rgb="FF123456"',
    'rgb="FFFAFAFA"',
    'rgb="FFCCCCCC"',
    'horizontal="center"',
    'wrapText="1"',
  ])
    expect(styles).toContain(item);
  const { workbook, warnings } = await decodeXlsx(bytes);
  expect(numberFormatAt(workbook, { row: 0, column: 0, sheetId: "1" })).toBe(
    "0.0%",
  );
  expect(warnings.join()).toMatch(/merges/);
});
it("blocks malformed layout metadata in a structured clone", () => {
  expect(() =>
    encodeXlsx(
      {
        ...sample(1900),
        layout: [
          {
            kind: "merge",
            sheetId: "s",
            row: 0,
            column: 0,
            rows: 1,
            columns: 2,
          },
        ],
      },
      "formatted",
    ),
  ).toThrow(/discard/);
});
it("blocks saving unverified conditional rules", () => {
  const e = createSpreadsheet({ workbook: sample(1900) });
  e.setConditions(0, [
    {
      row: 0,
      column: 0,
      sheetId: "s",
      rows: 1,
      columns: 1,
      expression: "A1>0",
      appearance: { bold: true },
    },
  ]);
  expect(() => encodeXlsx(e.getWorkbook(), "formatted")).toThrow(/conditional/);
  expect(() => encodeXlsx(e.getWorkbook(), "data-only")).toThrow(/conditional/);
});
it("writes typed TSV fields as scalars and a pasted equals expression as literal text", async () => {
  const { createAuthoredWorkbook } = await import("@dattum/core");
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ id: "s", name: "Sheet" }]),
  });
  const at = { row: 0, column: 0 };
  const preview = entry.previewPaste({
    sheetId: "s",
    anchor: at,
    extent: at,
    transactionId: "input",
    text: "0.125\tFALSE\t007\t=1+2",
  });
  if (!preview.ok) throw Error(preview.error.message);
  entry.commit(preview.previewId);
  const bytes = encodeXlsx(editor.getWorkbook(), "formatted");
  const sheet = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
  expect(sheet).not.toContain("<f>");
  expect(sheet).toContain('<c r="D1" t="inlineStr"><is><t>=1+2</t>');
  const { workbook } = await decodeXlsx(bytes);
  expect([...storedCells(workbook.sheets[0])].map((c) => c.value)).toEqual([
    0.125,
    false,
    "007",
    "=1+2",
  ]);
});
