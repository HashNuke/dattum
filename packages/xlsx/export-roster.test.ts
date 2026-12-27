import { createWorkbook, type Workbook } from "@dattum/core";
import { afterAll, beforeAll, expect, it, vi } from "vitest";
import { exportXlsx } from "./src/index.js";
import type { WorkbookJob } from "./src/job.js";
import { installWriterWorker } from "./writer-harness.js";

const book = createWorkbook([
  { id: "a", name: "Sales & stock" },
  { id: "b", name: "Orders" },
  { id: "c", name: "Catalog" },
]);
const options = {
  mode: "formatted",
  source: "new",
  blocked: [],
  activeSheetId: "a",
} as const;
type Request = Extract<WorkbookJob, { workbook: Workbook }>;
const transfer = vi.fn((job: Request): unknown => job);
beforeAll(async () => {
  await installWriterWorker((job) => ("workbook" in job ? transfer(job) : job));
});
afterAll(() => vi.unstubAllGlobals());

it.each([
  "missing manifest",
  "sheet removed",
  "sheet added",
  "reordered",
  "renamed",
  "different ID",
  "reclassified",
  "source marker",
  "active tab",
  "revision",
])("refuses a different worker snapshot with %s", async (change) => {
  transfer.mockImplementationOnce((job) => {
    const { workbook } = job;
    const { sheets } = workbook;
    const [a, b, c] = sheets;
    const replace = (sheets: Workbook["sheets"]) => ({
      ...job,
      workbook: { ...workbook, sheets },
    });
    switch (change) {
      case "missing manifest":
        return { ...job, manifest: undefined };
      case "sheet removed":
        return replace([a, c]);
      case "sheet added":
        return replace([...sheets, { ...b, id: "z", name: "New" }]);
      case "reordered":
        return replace([a, c, b]);
      case "renamed":
        return replace([a, { ...b, name: "New" }, c]);
      case "different ID":
        return replace([a, { ...b, id: "other" }, c]);
      case "reclassified":
        return replace([a, { ...b, visibility: "hidden" }, c]);
      case "source marker":
        return {
          ...job,
          workbook: {
            ...workbook,
            sourceHiddenSheets: { hidden: 1, veryHidden: 0 },
          },
        };
      case "active tab":
        return { ...job, activeSheetId: "c" };
      case "revision":
        return { ...job, workbook: { ...workbook, revision: 1 } };
    }
  });
  await expect(exportXlsx(book, options)).rejects.toMatchObject({
    name: "XlsxError",
  });
});

it.each(["name", "id", "visibility"] as const)(
  "does not read a computed worksheet %s before cloning",
  async (field) => {
    const [a, b, c] = book.sheets;
    const get = vi.fn(() => b[field]);
    const sheet = Object.defineProperty({ ...b }, field, {
      get,
      enumerable: true,
    });
    transfer.mockClear();
    await expect(
      exportXlsx({ ...book, sheets: [a, sheet, c] }, options),
    ).rejects.toMatchObject({ name: "XlsxError" });
    expect(get).not.toHaveBeenCalled();
    expect(transfer).not.toHaveBeenCalled();
  },
);

it("refuses a duplicate ID, name or inaccessible worksheet slot before worker startup", async () => {
  const [a, b, c] = book.sheets;
  const sheets = [a, b, c];
  const get = vi.fn(() => b);
  Object.defineProperty(sheets, 1, { get });
  transfer.mockClear();
  for (const broken of [
    [a, b, { ...c, id: "b" }],
    [a, b, { ...c, name: "orders" }],
    sheets,
  ]) {
    await expect(
      exportXlsx({ ...book, sheets: broken }, options),
    ).rejects.toMatchObject({ name: "XlsxError" });
  }
  expect(get).not.toHaveBeenCalled();
  expect(transfer).not.toHaveBeenCalled();
});

it("checks sheet identity even when a caller changes a later sheet while cloning", async () => {
  const [a, b, c] = structuredClone(book).sheets;
  Object.defineProperty(a, "rows", {
    enumerable: true,
    get() {
      Object.assign(c, { name: "Replacement" });
      return 0;
    },
  });
  await expect(
    exportXlsx({ ...book, sheets: [a, b, c] }, options),
  ).rejects.toMatchObject({ name: "XlsxError" });
});
