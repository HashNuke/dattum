import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbookEditor } from "@dattum/core";
import { expect, it, vi } from "vitest";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const caps = vi.hoisted(() => ({
  part: Infinity,
  total: Infinity,
  text: Infinity,
}));
vi.mock("./src/limit.js", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./src/limit.js")>()),
  get expandedTextLimit() {
    return caps.text;
  },
  get expandedPartLimit() {
    return caps.part;
  },
  get expandedBookLimit() {
    return caps.total;
  },
}));

it("charges unchanged files and the workbook recalculation flag to the same output budget", async () => {
  const source = new Uint8Array(
    readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
  );
  const parts = unzipSync(source);
  const path = "xl/worksheets/sheet1.xml";
  // Keep the input worksheet small enough for its own limit even before removing the cache.
  parts[path] = strToU8(strFromU8(parts[path]).replace("<v>10</v>", ""));
  const bytes = zipSync(parts, { mtime: new Date(2000, 0, 1) });
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  editor.apply(0, [
    { sheetId: workbook.sheets[0].id, row: 0, column: 1, value: 123456789 },
  ]);
  const check = () => preservedXlsx(bytes, editor.getWorkbook());
  caps.total =
    Object.values(parts).reduce((n, p) => n + p.length, 0) +
    8 +
    '<calcPr fullCalcOnLoad="1"/>'.length;
  expect(await check()).toMatchObject({ status: "ready" });
  caps.total--;
  await expect(check()).rejects.toMatchObject({ code: "limit" });
});

it("enforces the expanded text budget before preparing any large replacements", async () => {
  caps.total = Infinity;
  const bytes = new Uint8Array(
    readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
  );
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  editor.apply(0, [
    {
      sheetId: workbook.sheets[0].id,
      row: 1,
      column: 0,
      value: "&".repeat(200),
    },
  ]);
  caps.text =
    "Coffee".length +
    200 +
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main".length;
  const check = () => preservedXlsx(bytes, editor.getWorkbook());
  expect((await check()).status).toBe("ready");
  caps.text--;
  await expect(check()).rejects.toMatchObject({ code: "limit" });
});

it("counts every shared cell against the decoded limit, and its single escaped item against the part limit", async () => {
  caps.part = caps.total = caps.text = Infinity;
  const bytes = new Uint8Array(
    readFileSync(new URL("./fixtures/labels-strict.xlsx", import.meta.url)),
  );
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  const label = "&".repeat(900);
  editor.apply(
    0,
    workbook.sheets.flatMap((s) =>
      [0, 1, 2].map((row) => ({ row, column: 0, sheetId: s.id, value: label })),
    ),
  );
  const check = () => preservedXlsx(bytes, editor.getWorkbook());
  const result = await check();
  expect(result).toMatchObject({
    status: "ready",
    sharedStrings: { entries: 1, references: 6 },
  });
  if (result.status !== "ready") throw Error(result.status);
  const parts = unzipSync(new Uint8Array(result.bytes));
  caps.text = 6 * label.length;
  caps.part = parts["xl/sharedStrings.xml"].byteLength;
  caps.total = Object.values(parts).reduce((sum, p) => sum + p.byteLength, 0);
  expect((await check()).status).toBe("ready");
  for (const key of ["part", "text", "total"] as const) {
    caps[key]--;
    await expect(check()).rejects.toMatchObject({ code: "limit" });
    caps[key]++;
  }
});
