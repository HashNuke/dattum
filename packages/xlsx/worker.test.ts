import { it, expect, vi } from "vitest";
import { importXlsx } from "./src/index.js";

it("rejects oversized or cancelled requests before allocating a worker", async () => {
  await expect(
    importXlsx(new ArrayBuffer(32 * 1024 * 1024 + 1)),
  ).rejects.toMatchObject({ code: "limit" });
  await expect(
    importXlsx(new ArrayBuffer(1), { signal: AbortSignal.abort() }),
  ).rejects.toMatchObject({ code: "cancelled" });
});
it.each([null, 1, "true", {}])(
  "rejects a non-boolean hidden sheet opt-in %# before allocating a worker",
  async (value) => {
    await expect(
      importXlsx(new ArrayBuffer(1), { includeHiddenSheets: value as boolean }),
    ).rejects.toMatchObject({ code: "invalid" });
  },
);
it("transfers only an owned copy, terminates on cancellation and ignores stale replies", async () => {
  const instances: FakeWorker[] = [];
  class FakeWorker {
    terminate = vi.fn();
    onmessage?: (e: { data: unknown }) => void;
    constructor() {
      instances.push(this);
    }
    postMessage(
      data: { bytes: ArrayBuffer; includeHiddenSheets?: boolean },
      buffers: ArrayBuffer[],
    ) {
      expect(data.includeHiddenSheets).toBe(instances.length === 1);
      expect(buffers).toEqual([data.bytes]);
      structuredClone(data, { transfer: buffers });
    }
  }
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal("Worker", FakeWorker);
  const input = new ArrayBuffer(2);
  const controller = new AbortController();
  try {
    const result = importXlsx(input, {
      signal: controller.signal,
      includeHiddenSheets: true,
    });
    controller.abort();
    await expect(result).rejects.toMatchObject({ code: "cancelled" });
    expect(input.byteLength).toBe(2);
    expect(instances.at(-1)!.terminate).toHaveBeenCalledOnce();
    instances.at(-1)!.onmessage?.({ data: {} });
    await expect(importXlsx(input, { timeoutMs: 1 })).rejects.toMatchObject({
      code: "timeout",
    });
    expect(instances.at(-1)!.terminate).toHaveBeenCalledOnce();
  } finally {
    vi.unstubAllGlobals();
  }
});
it("normalizes copy and worker transport failures and cleans up", async () => {
  const terminate = vi.fn();
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      terminate = terminate;
      postMessage() {
        throw new DOMException("broken", "DataCloneError");
      }
    },
  );
  try {
    const detached = new ArrayBuffer(1);
    structuredClone(detached, { transfer: [detached] });
    await expect(importXlsx(detached)).rejects.toMatchObject({
      code: "invalid",
    });
    await expect(importXlsx(new ArrayBuffer(1))).rejects.toMatchObject({
      code: "worker",
    });
    expect(terminate).toHaveBeenCalledTimes(2);
  } finally {
    vi.unstubAllGlobals();
  }
});
import { exportXlsx } from "./src/index.js";
import { createWorkbook } from "@dattum/core";
it("requires a data-only decision and rejects blocked or cancelled exports", async () => {
  const book = createWorkbook([{ id: "s", name: "Test" }]);
  await expect(
    exportXlsx(book, { mode: "data-only", blocked: ["Pivot"] }),
  ).rejects.toMatchObject({ code: "invalid" });
  await expect(
    exportXlsx(book, {
      mode: "data-only",
      blocked: [],
      signal: AbortSignal.abort(),
    }),
  ).rejects.toMatchObject({ code: "cancelled" });
  await expect(
    exportXlsx(book, { mode: "ordinary" as "data-only", blocked: [] }),
  ).rejects.toMatchObject({ code: "invalid" });
});
it("separates decode time from cross-thread delivery", async () => {
  const workbook = createWorkbook([{ id: "a", name: "Test" }]);
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      onmessage!: (e: { data: unknown }) => void;
      terminate() {}
      postMessage() {
        this.onmessage({
          data: {
            sentAt: performance.timeOrigin + performance.now() - 10,
            result: {
              workbook,
              dialect: "transitional",
              declaration: "undeclared",
              edition: "unknown",
              observedParts: [],
              decodeMs: 5,
              warnings: [],
              blocked: [],
            },
          },
        });
      }
    },
  );
  try {
    const result = await importXlsx(new ArrayBuffer(1));
    expect(result.decodeMs).toBe(5);
    expect(result.deliveryMs).toBeGreaterThanOrEqual(9);
  } finally {
    vi.unstubAllGlobals();
  }
});
it("accepts a source owned by an embedding frame while rejecting array views", async () => {
  const { runInNewContext } = await import("node:vm");
  const source = runInNewContext("new ArrayBuffer(16)") as ArrayBuffer;
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      onmessage!: (e: { data: unknown }) => void;
      terminate() {}
      postMessage({ bytes }: { bytes: ArrayBuffer }) {
        expect(bytes.byteLength).toBe(16);
        this.onmessage({ data: { code: "corrupt", error: "Not a ZIP" } });
      }
    },
  );
  try {
    await expect(importXlsx(source)).rejects.toMatchObject({ code: "corrupt" });
    expect(source.byteLength).toBe(16);
    await expect(
      importXlsx(new Uint8Array(16) as unknown as ArrayBuffer),
    ).rejects.toMatchObject({ code: "invalid" });
  } finally {
    vi.unstubAllGlobals();
  }
});
it("sends the exact native source bytes even if a buffer subclass changes allocation size", async () => {
  class HeaderBuffer extends ArrayBuffer {
    constructor(n: number) {
      super(n + 4);
    }
  }
  const input = new HeaderBuffer(8);
  new Uint8Array(input).fill(42);
  let actual: Uint8Array | undefined;
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      onmessage!: (e: { data: unknown }) => void;
      terminate() {}
      postMessage({ bytes }: { bytes: ArrayBuffer }) {
        actual = new Uint8Array(bytes);
        this.onmessage({ data: { code: "corrupt", error: "Not a ZIP" } });
      }
    },
  );
  try {
    await expect(importXlsx(input)).rejects.toMatchObject({ code: "corrupt" });
    expect(actual).toEqual(new Uint8Array(12).fill(42));
    expect(input.byteLength).toBe(12);
  } finally {
    vi.unstubAllGlobals();
  }
});
