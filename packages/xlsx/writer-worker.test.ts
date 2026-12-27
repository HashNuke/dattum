import { strFromU8, unzipSync } from "fflate";
import { expect, it, vi, afterEach } from "vitest";
import { exportXlsx, type ExportOptions } from "./src/index.js";
import { writerSample } from "./writer-sample.js";
import { checkWriterDialect } from "./writer-contract.js";
import { salesTable } from "../../apps/playground/src/sales-table.js";

const book = writerSample(1904);
const dataOnly = { mode: "data-only", blocked: [] } as const;
const formatted = { mode: "formatted", source: "new", blocked: [] } as const;
afterEach(() => vi.unstubAllGlobals());
it("honors the dialect in both export paths across structured clone", async () => {
  const stub = {
    postMessage: vi.fn(),
    onmessage: undefined as
      undefined | ((event: { data: unknown }) => Promise<void>),
  };
  vi.stubGlobal("self", stub);
  vi.stubGlobal("__DATTUM_WORKER__", "");
  const dispose = vi.fn();
  let tamper = false;
  vi.stubGlobal(
    "Worker",
    class {
      terminate = dispose;
      onmessage!: (e: { data: unknown }) => void;
      postMessage(job: object) {
        stub.postMessage.mockImplementationOnce((result: unknown) =>
          this.onmessage({ data: structuredClone(result) }),
        );
        void stub.onmessage!({
          data: structuredClone(tamper ? { ...job, pivot: {} } : job),
        });
      }
    },
  );
  await import("./src/worker.js");
  for (const options of [dataOnly, formatted]) {
    for (const dialect of ["strict", "transitional", undefined] as const) {
      const out = await exportXlsx(book, {
        ...options,
        dialect,
        activeSheetId: "two",
      });
      expect(
        strFromU8(unzipSync(new Uint8Array(out))["xl/workbook.xml"]),
      ).toContain('activeTab="1"');
      checkWriterDialect(new Uint8Array(out), dialect ?? "transitional");
    }
  }
  const output = await exportXlsx(salesTable().editor.getWorkbook(), {
    ...formatted,
    dialect: "strict",
  });
  checkWriterDialect(new Uint8Array(output), "strict");
  const model = salesTable();
  const sales = model.editor.getWorkbook();
  const report = await exportXlsx(sales, {
    ...formatted,
    dialect: "strict",
    pivot: {
      source: "SalesData",
      sheetId: "summary",
      revision: sales.revision,
      definition: model.getSnapshot().pivot.definition,
    },
  });
  checkWriterDialect(new Uint8Array(report), "strict");
  // Structured clone omits inherited and non-enumerable filters. Check
  // the public request before it is sent to the worker in either dialect.
  for (const dialect of ["strict", "transitional"] as const) {
    const definition = model.getSnapshot().pivot.definition;
    const filter = { field: "Product", equals: "Tea" };
    for (const filtered of [
      Object.defineProperty({ ...definition }, "filter", {
        value: filter,
        enumerable: false,
      }),
      Object.assign(
        Object.create({
          get filter() {
            return filter;
          },
        }),
        {
          row: definition.row,
          column: definition.column,
          value: definition.value,
          aggregate: definition.aggregate,
        },
      ),
    ]) {
      await expect(
        exportXlsx(sales, {
          ...formatted,
          dialect,
          pivot: {
            source: "SalesData",
            sheetId: "summary",
            revision: sales.revision,
            definition: filtered,
          },
        }),
      ).rejects.toMatchObject({ name: "XlsxError", code: "unsupported" });
    }
  }
  expect(dispose).toHaveBeenCalledTimes(8);
  tamper = true;
  await expect(
    exportXlsx(book, { ...formatted, dialect: "strict" }),
  ).rejects.toMatchObject({ name: "XlsxError", code: "invalid" });
  expect(dispose).toHaveBeenCalledTimes(9);
});
it("checks permission and requested vocabulary before worker allocation", async () => {
  const worker = vi.fn();
  vi.stubGlobal("Worker", worker);
  vi.stubGlobal("__DATTUM_WORKER__", "");
  for (const options of [
    { ...dataOnly, dialect: "other" },
    { ...dataOnly, dialect: null },
    { ...formatted, dialect: false },
    { ...formatted, activeSheetId: "" },
    { ...dataOnly, activeSheetId: "not-a-sheet" },
    { ...dataOnly, activeSheetId: null },
    { ...formatted, dialect: "strict", source: "import" },
    { ...formatted, dialect: "strict", blocked: ["signed"] },
    { ...dataOnly, dialect: "strict", blocked: ["images"] },
    { ...dataOnly, dialect: "strict", pivot: {} },
  ])
    await expect(
      exportXlsx(book, options as ExportOptions),
    ).rejects.toMatchObject({ name: "XlsxError", code: "invalid" });
  await expect(
    exportXlsx(salesTable().editor.getWorkbook(), {
      ...dataOnly,
      dialect: "strict",
    }),
  ).rejects.toMatchObject({ code: "unsupported" });
  await expect(
    exportXlsx(book, { ...formatted, dialect: "strict", pivot: {} as never }),
  ).rejects.toMatchObject({ code: "invalid" });
  await expect(
    exportXlsx(book, {
      ...formatted,
      dialect: "strict",
      signal: AbortSignal.abort(),
    }),
  ).rejects.toMatchObject({ code: "cancelled" });
  expect(worker).not.toHaveBeenCalled();
});
it("terminates Strict output workers on cancellation and timeout", async () => {
  const terminate = vi.fn();
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      terminate = terminate;
      postMessage() {}
    },
  );
  const controller = new AbortController();
  const pending = exportXlsx(book, {
    ...formatted,
    dialect: "strict",
    signal: controller.signal,
  });
  controller.abort();
  await expect(pending).rejects.toMatchObject({ code: "cancelled" });
  await expect(
    exportXlsx(book, { ...dataOnly, dialect: "strict", timeoutMs: 1 }),
  ).rejects.toMatchObject({ code: "timeout" });
  expect(terminate).toHaveBeenCalledTimes(2);
});
