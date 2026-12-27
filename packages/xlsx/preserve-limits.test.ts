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
