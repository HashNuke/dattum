import { afterAll, beforeAll, beforeEach, expect, it, vi } from "vitest";
import { createWorkbook, type Workbook } from "@dattum/core";
import {
  exportXlsx,
  reviewXlsxExport,
  type ExportOptions,
} from "./src/index.js";
import { encodeXlsx } from "./src/export.js";
import { installWriterWorker } from "./writer-harness.js";
import { hiddenOutputSample } from "./hidden-output-sample.js";
import type { WorkbookJob } from "./src/job.js";

vi.mock("./src/export.js", { spy: true });
vi.mock("./src/limit.js", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./src/limit.js")>()),
  cellLimit: 20,
  expandedTextLimit: 64,
}));
const settings = {
  source: "new",
  blocked: [],
  includeHiddenSheets: true,
} as const;
const source = hiddenOutputSample();
type Out = Extract<WorkbookJob, { workbook: Workbook }>;
const transfer = vi.fn((job: Out): unknown => job);
let stop: ReturnType<typeof vi.fn>;
beforeAll(async () => {
  stop = await installWriterWorker((job) =>
    "workbook" in job ? transfer(job) : job,
  );
});
beforeEach(() => {
  transfer.mockReset();
  vi.mocked(encodeXlsx).mockClear();
  stop.mockClear();
});
afterAll(() => vi.unstubAllGlobals());

it.each(["data-only", "formatted"] as const)(
  "reviews %s without returning cells or writing a file",
  async (mode) => {
    for (const dialect of ["strict", "transitional"] as const) {
      for (const activeSheetId of [undefined, "13"]) {
        const result = await reviewXlsxExport(source, {
          mode,
          dialect,
          activeSheetId,
          ...settings,
        });
        expect(result).toEqual({
          mode,
          dialect,
          openingSheet: activeSheetId ? "Catalog" : "Orders",
          hidden: 1,
          veryHidden: 1,
        });
        expect(Object.isFrozen(result)).toBe(true);
        expect(JSON.stringify(result)).not.toMatch(/Rates|Internal|B2/);
      }
    }
    expect(encodeXlsx).not.toHaveBeenCalled();
    expect(stop).toHaveBeenCalledTimes(4);
  },
);
it("reviews a visible file using default choices", async () => {
  const book = createWorkbook([{ id: "a", name: "Main" }]);
  await expect(
    reviewXlsxExport(book, { mode: "data-only", blocked: [] }),
  ).resolves.toEqual({
    mode: "data-only",
    dialect: "transitional",
    hidden: 0,
    veryHidden: 0,
    openingSheet: "Main",
  });
  expect(encodeXlsx).not.toHaveBeenCalled();
});
function formulas(formula: string, visibility?: "hidden" | "veryHidden") {
  return createWorkbook([
    { id: "a", name: "Main" },
    {
      id: "b",
      name: "NotesCanary",
      visibility,
      cells: [{ row: 2, column: 3, value: { formula, cached: 123 } }],
    },
  ]);
}
const options = { ...settings, mode: "formatted" } as const;
for (const visibility of ["hidden", "veryHidden", undefined] as const) {
  it(
    "rejects exactly the writer formula subset on " +
      (visibility ?? "visible") +
      " sheets",
    async () => {
      for (const formula of ["SUM($A$1:B3)", "B2*2", "$A$1/4"]) {
        await reviewXlsxExport(formulas(formula, visibility), options);
      }
      expect(encodeXlsx).not.toHaveBeenCalled();
      for (const formula of [
        "SUM(A1:A3,B1:B3)",
        "Main!A1+2",
        "PrivateTag(A2)",
        "INDIRECT(A1)",
      ]) {
        const book = formulas(formula, visibility);
        const ref = await exportXlsx(book, options).catch((e) => e);
        vi.mocked(encodeXlsx).mockClear();
        expect(ref.code).toBe("unsupported");
        expect(ref.message).toMatch(
          visibility ? /D3 on a hidden worksheet/ : /D3 on “NotesCanary”/,
        );
        await expect(reviewXlsxExport(book, options)).rejects.toMatchObject({
          name: "XlsxError",
          code: ref.code,
          message: ref.message,
        });
        expect(encodeXlsx).not.toHaveBeenCalled();
      }
    },
  );
}
it.each(["cell count", "text length"] as const)(
  "checks the combined %s limit across tabs",
  async (limit) => {
    const cells = Array.from(
      { length: limit === "cell count" ? 11 : 2 },
      (_, column) => ({
        row: 0,
        column,
        value: limit === "cell count" ? 1 : "x".repeat(17),
      }),
    );
    const book = createWorkbook([
      { id: "a", name: "Main", cells },
      { id: "b", name: "NotesCanary", visibility: "hidden", cells },
    ]);
    await expect(reviewXlsxExport(book, options)).rejects.toMatchObject({
      code: "limit",
    });
    expect(encodeXlsx).not.toHaveBeenCalled();
  },
);
it("refuses a stale, unpermitted or blocked source before checking cells", async () => {
  for (const bad of [
    { ...options, blocked: ["unverified"] },
    { ...options, includeHiddenSheets: false },
    { ...options, activeSheetId: "99" },
  ])
    await expect(
      reviewXlsxExport(source, bad as ExportOptions),
    ).rejects.toMatchObject({ name: "XlsxError" });
  await expect(
    reviewXlsxExport(
      { ...source, sourceHiddenSheets: { hidden: 1, veryHidden: 1 } },
      options,
    ),
  ).rejects.toMatchObject({ code: "unsupported" });
  await expect(
    reviewXlsxExport(source, { ...options, signal: AbortSignal.abort() }),
  ).rejects.toMatchObject({ code: "cancelled" });
  expect(transfer).not.toHaveBeenCalled();
  expect(encodeXlsx).not.toHaveBeenCalled();
});
it.each([
  "order",
  "state",
  "revision",
  "dialect",
  "mode",
  "review",
  "manifest",
])("rejects %s changes after transfer during review", async (choice) => {
  transfer.mockImplementationOnce((job) => {
    const { workbook } = job;
    switch (choice) {
      case "order":
        return {
          ...job,
          workbook: { ...workbook, sheets: [...workbook.sheets].reverse() },
        };
      case "state":
        return {
          ...job,
          workbook: {
            ...workbook,
            sheets: workbook.sheets.map((s) => ({
              ...s,
              visibility: "visible",
            })),
          },
        };
      case "revision":
        return { ...job, workbook: { ...workbook, revision: 1 } };
      case "dialect":
        return { ...job, dialect: "strict" };
      case "mode":
        return { ...job, mode: "data-only" };
      case "review":
        return { ...job, review: false };
      case "manifest":
        return { ...job, manifest: undefined };
    }
  });
  await expect(reviewXlsxExport(source, options)).rejects.toMatchObject({
    code: "invalid",
  });
  expect(transfer).toHaveBeenCalledOnce();
});
it("rejects interruption during worker delivery without returning a review", async () => {
  const cancel = new AbortController();
  transfer.mockImplementationOnce((job) => {
    cancel.abort();
    return job;
  });
  await expect(
    reviewXlsxExport(source, { ...options, signal: cancel.signal }),
  ).rejects.toMatchObject({ code: "cancelled" });
  expect(stop).toHaveBeenCalledOnce();
  expect(encodeXlsx).not.toHaveBeenCalled();
});

it("terminates a review on timeout and drops a result cancelled just after delivery", async () => {
  const stub = vi.fn();
  const real = globalThis.Worker;
  const cancel = new AbortController();
  try {
    vi.stubGlobal(
      "Worker",
      class {
        terminate = stub;
        onmessage!: (event: { data: unknown }) => void;
        postMessage({ mode, dialect }: { mode: string; dialect: string }) {
          if (mode === "data-only") return;
          this.onmessage({
            data: {
              result: {
                mode,
                dialect,
                openingSheet: "Main",
                hidden: 0,
                veryHidden: 0,
              },
            },
          });
          cancel.abort();
        }
      },
    );
    await expect(
      reviewXlsxExport(source, { ...options, mode: "data-only", timeoutMs: 1 }),
    ).rejects.toMatchObject({ code: "timeout" });
    await expect(
      reviewXlsxExport(source, { ...options, signal: cancel.signal }),
    ).rejects.toMatchObject({ code: "cancelled" });
    expect(stub).toHaveBeenCalledTimes(2);
  } finally {
    vi.stubGlobal("Worker", real);
  }
});
