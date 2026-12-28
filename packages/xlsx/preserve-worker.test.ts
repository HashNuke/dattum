import { readFileSync } from "node:fs";
import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { afterEach, expect, vi, it } from "vitest";
import { XlsxError } from "./src/index.js";
import { decodeXlsx } from "./src/import.js";
import {
  preparePreservedXlsx,
  XlsxError as PreserveError,
} from "./src/preserve.js";

const source = () =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/metadata-strict.xlsx", import.meta.url)),
  );
const original = (await decodeXlsx(source())).workbook;
function edit() {
  const editor = createWorkbookEditor(original);
  editor.apply(0, [{ sheetId: "1", row: 0, column: 1, value: 8 }]);
  return structuredClone(editor.getWorkbook());
}
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

it("takes both snapshots synchronously, transfers only the candidate and never takes ownership of the original", async () => {
  const stub = {
    postMessage: vi.fn(),
    onmessage: undefined as
      undefined | ((event: { data: unknown }) => Promise<void>),
  };
  const dispose = vi.fn(),
    posted = vi.fn();
  const bytes = source(),
    edited = edit();
  const delivered: number[] = [];
  vi.stubGlobal("self", stub);
  vi.stubGlobal("__DATTUM_PRESERVE_WORKER__", "preserve");
  vi.stubGlobal(
    "Worker",
    class {
      terminate = dispose;
      onmessage!: (e: { data: unknown }) => void;
      postMessage(job: { bytes: ArrayBuffer }, transfer: Transferable[]) {
        expect(job.bytes).not.toBe(bytes.buffer);
        expect(transfer).toEqual([job.bytes]);
        const data = structuredClone(job, { transfer });
        posted();
        stub.postMessage.mockImplementationOnce(
          (
            reply: { result?: { bytes?: ArrayBuffer } },
            options?: StructuredSerializeOptions,
          ) => {
            delivered.push(options?.transfer?.length ?? 0);
            if (reply.result?.bytes)
              expect(options?.transfer).toEqual([reply.result.bytes]);
            this.onmessage({ data: structuredClone(reply, options) });
          },
        );
        queueMicrotask(() => void stub.onmessage!({ data }));
      }
    },
  );
  await import("./src/preserve-worker.js");
  expect(PreserveError).toBe(XlsxError);
  const pending = preparePreservedXlsx(bytes.buffer, edited);
  expect(posted).toHaveBeenCalledTimes(1);
  expect(bytes).toEqual(source());
  bytes.fill(0);
  Object.assign(edited.sheets[0].blocks[0][0], { 1: 99 });
  const result = await pending;
  expect(result.status).toBe("ready");
  if (result.status !== "ready") throw Error(result.status);
  expect(result.deliveryMs).toBeGreaterThanOrEqual(0);
  expect(result.changedCells).toBe(1);
  expect(result.sourceLocation).toBe(true);
  const reopened = await decodeXlsx(new Uint8Array(result.bytes));
  expect(
    readStoredCell(reopened.workbook.sheets[0], { row: 0, column: 1 }),
  ).toBe(8);
  const next = source();
  const unchanged = await preparePreservedXlsx(next.buffer, original);
  expect(unchanged.status).toBe("unchanged");
  expect(unchanged).not.toHaveProperty("bytes");
  const refused = await preparePreservedXlsx(next.buffer, {
    ...edited,
    dateSystem: 1904,
  });
  expect(refused).toMatchObject({ status: "refused", reason: "edit" });
  expect(refused).not.toHaveProperty("bytes");
  await expect(
    preparePreservedXlsx(source().slice(0, -8).buffer, edited),
  ).rejects.toMatchObject({
    code: "corrupt",
    message: "Expected an unencrypted XLSX archive",
  });
  expect((await preparePreservedXlsx(next.buffer, edit())).status).toBe(
    "ready",
  );
  expect(next).toEqual(source());
  for (const copy of [result, unchanged, refused])
    expect(copy).not.toHaveProperty("retainedSheetDimensions");
  const measured = new Uint8Array(
    readFileSync(
      new URL("./fixtures/exact-ranges-strict.xlsx", import.meta.url),
    ),
  );
  const editor = createWorkbookEditor((await decodeXlsx(measured)).workbook);
  editor.apply(0, [{ sheetId: "74", row: 0, column: 1, value: 8 }]);
  const saved = await preparePreservedXlsx(
    measured.buffer,
    editor.getWorkbook(),
  );
  expect(saved).toMatchObject({ status: "ready", retainedSheetDimensions: 2 });
  expect(delivered).toEqual([1, 0, 0, 0, 1, 1]);
  expect(dispose).toHaveBeenCalledTimes(6);
});

it("uses the same worker bounds for editing and discards cancelled and timed-out jobs", async () => {
  const dispose = vi.fn(),
    started = vi.fn();
  vi.stubGlobal("__DATTUM_PRESERVE_WORKER__", "preserve");
  vi.stubGlobal(
    "Worker",
    class {
      terminate = dispose;
      constructor() {
        started();
      }
      postMessage() {}
    },
  );
  const bytes = source(),
    current = edit();
  const controller = new AbortController();
  await expect(
    preparePreservedXlsx(bytes.buffer, current, {
      signal: AbortSignal.abort(),
    }),
  ).rejects.toMatchObject({ code: "cancelled" });
  await expect(
    preparePreservedXlsx(new ArrayBuffer(33554433), current),
  ).rejects.toMatchObject({ code: "limit" });
  await expect(
    preparePreservedXlsx(bytes.buffer, current, { timeoutMs: 0 }),
  ).rejects.toThrow(RangeError);
  expect(started).not.toHaveBeenCalled();
  const pending = preparePreservedXlsx(bytes.buffer, current, {
    signal: controller.signal,
  });
  controller.abort();
  await expect(pending).rejects.toMatchObject({ code: "cancelled" });
  await expect(
    preparePreservedXlsx(bytes.buffer, current, { timeoutMs: 1 }),
  ).rejects.toMatchObject({ code: "timeout" });
  expect(dispose).toHaveBeenCalledTimes(2);
  expect(bytes).toEqual(source());
  expect(current).toEqual(edit());
});
