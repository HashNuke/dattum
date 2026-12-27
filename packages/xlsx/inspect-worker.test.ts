import { readFileSync } from "node:fs";
import { strToU8, zipSync } from "fflate";
import { expect, vi, it } from "vitest";
import { inspectXlsx } from "./src/inspect.js";
import { XlsxError } from "./src/index.js";

it("returns a standalone immutable report from an owned worker copy, with partial visibility and clean termination", async () => {
  const stub = {
    postMessage: vi.fn(),
    onmessage: undefined as
      undefined | ((event: { data: unknown }) => Promise<void>),
  };
  const dispose = vi.fn();
  const posted = vi.fn();
  const original = new Uint8Array(
    readFileSync(new URL("./fixtures/calc-catalog.xlsx", import.meta.url)),
  );
  vi.stubGlobal("self", stub);
  vi.stubGlobal("__DATTUM_INSPECT_WORKER__", "inspect");
  vi.stubGlobal(
    "Worker",
    class {
      terminate = dispose;
      onmessage!: (e: { data: unknown }) => void;
      postMessage(job: { bytes: ArrayBuffer }, transfer: Transferable[]) {
        expect(job.bytes).not.toBe(original.buffer);
        posted();
        stub.postMessage.mockImplementationOnce(
          (
            data: { result?: unknown },
            options?: StructuredSerializeOptions,
          ) => {
            expect(options?.transfer?.length).toBe(data.result ? 7 : undefined);
            this.onmessage({ data: structuredClone(data, options) });
          },
        );
        void stub.onmessage!({ data: structuredClone(job, { transfer }) });
      }
    },
  );
  try {
    await import("./src/inspect-worker.js");
    const result = await inspectXlsx(original.buffer);
    expect(result.parts).toHaveLength(11);
    expect(result.zip64).toEqual({ directory: false, entries: 0 });
    const zip64 = await inspectXlsx(
      new Uint8Array(
        readFileSync(
          new URL("./fixtures/zip64/Always-stream.xlsx", import.meta.url),
        ),
      ).buffer,
    );
    expect(zip64.zip64).toEqual({ directory: true, entries: 7 });
    expect(Object.isFrozen(zip64.zip64)).toBe(true);
    expect(original.length).toBe(6025);
    expect(result.status).toBe("indexed");
    expect(Object.isFrozen(result.parts[0])).toBe(true);
    expect(result.connections("package", "outgoing").length).toBeGreaterThan(0);
    expect(result.inspectMs).toBeGreaterThanOrEqual(0);
    expect(result.deliveryMs).toBeGreaterThanOrEqual(0);
    expect(result.reportBytes).toBeGreaterThan(0);
    const broken = zipSync({ "[Content_Types].xml": strToU8("<not-valid/>") });
    const partial = await inspectXlsx(broken.buffer);
    expect(partial.zip64).toEqual({ directory: false, entries: 0 });
    expect(partial.issue?.code).toBe("corrupt");
    expect(partial.status).toBe("partial");
    expect(partial.parts).toHaveLength(1);
    const rejected = inspectXlsx(new ArrayBuffer(0));
    await expect(rejected).rejects.toBeInstanceOf(XlsxError);
    await expect(rejected).rejects.toMatchObject({ code: "corrupt" });
    expect(posted).toHaveBeenCalledTimes(4);
    expect(dispose).toHaveBeenCalledTimes(4);
  } finally {
    vi.unstubAllGlobals();
  }
});
it("ends inspection on timeout or cancellation and applies the same input budget", async () => {
  const terminate = vi.fn(),
    started = vi.fn();
  vi.stubGlobal("__DATTUM_INSPECT_WORKER__", "inspect");
  vi.stubGlobal(
    "Worker",
    class {
      terminate = terminate;
      constructor() {
        started();
      }
      postMessage() {}
    },
  );
  try {
    const bytes = new ArrayBuffer(8);
    await expect(
      inspectXlsx(bytes, { signal: AbortSignal.abort() }),
    ).rejects.toMatchObject({ code: "cancelled" });
    await expect(
      inspectXlsx(new ArrayBuffer(32 * 1024 * 1024 + 1)),
    ).rejects.toMatchObject({ code: "limit" });
    await expect(inspectXlsx(bytes, { timeoutMs: 0 })).rejects.toThrow(
      RangeError,
    );
    expect(started).not.toHaveBeenCalled();
    const controller = new AbortController();
    const response = inspectXlsx(bytes, { signal: controller.signal });
    controller.abort();
    await expect(response).rejects.toMatchObject({ code: "cancelled" });
    await expect(inspectXlsx(bytes, { timeoutMs: 1 })).rejects.toMatchObject({
      code: "timeout",
    });
    expect(terminate).toHaveBeenCalledTimes(2);
    expect(bytes.byteLength).toBe(8);
  } finally {
    vi.unstubAllGlobals();
  }
});
