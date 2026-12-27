import { afterAll, beforeAll, beforeEach, expect, it, vi } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createWorkbook, type Workbook } from "@dattum/core";
import {
  exportXlsx,
  reviewXlsxExport,
  importXlsx,
  type ExportOptions,
} from "./src/index.js";
import type { WorkbookJob } from "./src/job.js";
import { installWriterWorker } from "./writer-harness.js";

const book = createWorkbook([
  { id: "a", name: "Tea", cells: [{ row: 7, column: 1, value: "Tea" }] },
]);
const base = { mode: "data-only", blocked: [] } as const;
type WriteJob = Extract<WorkbookJob, { workbook: Workbook }>;
const transfer = vi.fn((job: WriteJob): unknown => job);
beforeAll(async () => {
  await installWriterWorker((job) => ("workbook" in job ? transfer(job) : job));
});
beforeEach(() => {
  transfer.mockReset();
});
afterAll(() => vi.unstubAllGlobals());

for (const dialect of ["strict", "transitional"] as const) {
  for (const mode of ["data-only", "formatted"] as const) {
    it(`sends a single dimension choice to the ${dialect} ${mode} worker`, async () => {
      const options = {
        mode,
        source: "new",
        blocked: [],
        dialect,
        includeSheetDimensions: true,
      } as const;
      const review = await reviewXlsxExport(book, options);
      expect(review).toMatchObject({ mode, dialect });
      const bytes = await exportXlsx(book, options);
      expect(
        transfer.mock.calls.map(([job]) => [
          job.review,
          job.includeSheetDimensions,
        ]),
      ).toEqual([
        [true, true],
        [false, true],
      ]);
      const xml = strFromU8(
        unzipSync(new Uint8Array(bytes))["xl/worksheets/sheet1.xml"],
      );
      expect(xml).toContain('<dimension ref="B8"/>');
      const file = await importXlsx(bytes);
      expect(file.sheetDimensions).toEqual([
        {
          sheetId: "1",
          declaration: { status: "valid", ref: "B8" },
          cellRecords: "B8",
        },
      ]);
    });
  }
}

for (const [name, run] of [
  ["review", reviewXlsxExport],
  ["write", exportXlsx],
] as const) {
  it(
    "rejects invalid dimension flags before " +
      name +
      " without reading getters",
    async () => {
      const key = "includeSheetDimensions";
      const get = vi.fn(() => true);
      for (const options of [
        ...["true", 1, null, {}, []].map((value) => ({
          ...base,
          [key]: value,
        })),
        Object.assign(Object.create({ [key]: true }), base),
        Object.defineProperty({ ...base }, key, { get, enumerable: true }),
        Object.defineProperty({ ...base }, key, { value: true }),
      ]) {
        await expect(run(book, options as ExportOptions)).rejects.toMatchObject(
          { name: "XlsxError" },
        );
      }
      expect(get).not.toHaveBeenCalled();
      expect(transfer).not.toHaveBeenCalled();
    },
  );
  it.each([false, true, "true", null, undefined])(
    "refuses a changed choice in transit in " + name + " (%s)",
    async (changed) => {
      transfer.mockImplementationOnce((job) => ({
        ...job,
        includeSheetDimensions: changed,
      }));
      await expect(
        run(book, { ...base, includeSheetDimensions: changed !== true }),
      ).rejects.toMatchObject({ code: "invalid" });
      expect(transfer).toHaveBeenCalledOnce();
    },
  );
  it(
    "keeps copy restrictions when requesting dimensions for " + name,
    async () => {
      const options = { ...base, includeSheetDimensions: true };
      await expect(
        run(book, { ...options, blocked: ["file restrictions"] }),
      ).rejects.toMatchObject({ code: "invalid" });
      await expect(
        run(book, { ...options, signal: AbortSignal.abort() }),
      ).rejects.toMatchObject({ code: "cancelled" });
      expect(transfer).not.toHaveBeenCalled();
    },
  );
}

it("keeps the original data-only default for visible worksheets", async () => {
  for (const options of [
    base,
    { ...base, includeSheetDimensions: false },
    { ...base, includeSheetDimensions: undefined },
  ]) {
    const file = await importXlsx(await exportXlsx(book, options));
    expect(file.sheetDimensions?.[0].declaration).toEqual({ status: "absent" });
  }
  const rebuilt = await importXlsx(
    await exportXlsx(book, { ...base, includeSheetDimensions: true }),
  );
  expect(rebuilt.sheetDimensions?.[0].declaration).toEqual({
    status: "valid",
    ref: "B8",
  });
});
