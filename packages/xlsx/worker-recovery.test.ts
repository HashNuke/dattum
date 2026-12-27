import { afterEach, expect, it, vi } from "vitest";
import { createWorkbook } from "@dattum/core";
import { importXlsx, type XlsxImport } from "./src/index.js";

const success: XlsxImport = {
  workbook: createWorkbook([{ name: "Recovered", id: "s" }]),
  dialect: "transitional",
  declaration: "undeclared",
  edition: "unknown",
  observedParts: [],
  blocked: [],
  warnings: [],
  decodeMs: 1,
  deliveryMs: 1,
};

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

function workers() {
  const started: TestWorker[] = [];
  let action = "reply";
  class TestWorker {
    onmessage: ((e: { data: unknown }) => void) | null = null;
    onerror: (() => void) | null = null;
    onmessageerror: (() => void) | null = null;
    terminate = vi.fn();
    constructor() {
      if (action === "startup") throw Error("No worker");
      started.push(this);
    }
    postMessage() {
      if (action === "post") throw Error("Could not post");
      if (action === "reply") this.reply();
    }
    reply() {
      this.onmessage?.({
        data: {
          sentAt: performance.timeOrigin + performance.now(),
          result: success,
        },
      });
    }
  }
  vi.stubGlobal("Worker", TestWorker);
  vi.stubGlobal("__DATTAM_WORKER__", "");
  const revoke = vi.spyOn(URL, "revokeObjectURL");
  return {
    started,
    revoke,
    next(kind: string) {
      action = kind;
    },
  };
}

it.each(["startup", "post", "error", "messageerror", "timeout", "cancel"])(
  "releases the previous job on %s and accepts the next workbook",
  async (event) => {
    vi.useFakeTimers();
    const pool = workers();
    pool.next(event);
    const input = new Uint8Array([5, 4, 3]).buffer;
    const controller = new AbortController();
    const remove = vi.spyOn(controller.signal, "removeEventListener");
    const result = importXlsx(input, {
      signal: controller.signal,
      timeoutMs: 10,
    });
    const check = expect(result).rejects.toMatchObject({
      code:
        event === "timeout"
          ? "timeout"
          : event === "cancel"
            ? "cancelled"
            : "worker",
    });
    const first = pool.started[0];
    const pending = first?.onmessage;
    if (event === "cancel") controller.abort();
    if (event === "timeout") vi.advanceTimersByTime(10);
    if (event === "error" || event === "messageerror") first[`on${event}`]?.();
    await check;
    expect(vi.getTimerCount()).toBe(0);
    expect(pool.started.length).toBe(event === "startup" ? 0 : 1);
    if (first) {
      expect(first.terminate).toHaveBeenCalledOnce();
      expect(remove).toHaveBeenCalledOnce();
      expect(first.onmessage).toBeNull();
      expect(first.onerror).toBeNull();
      expect(first.onmessageerror).toBeNull();
    }
    pool.next("hold");
    // Delivery queued before termination must not affect a subsequent job.
    const next = importXlsx(input);
    pending?.({ data: { code: "corrupt", error: "old job" } });
    pool.started.at(-1)!.reply();
    expect((await next).workbook.sheets[0].name).toBe("Recovered");
    expect(pool.started.at(-1)).not.toBe(first);
    expect(pool.started.at(-1)!.terminate).toHaveBeenCalledOnce();
    expect(pool.revoke).toHaveBeenCalledTimes(2);
    expect(new Uint8Array(input)).toEqual(new Uint8Array([5, 4, 3]));
    expect(vi.getTimerCount()).toBe(0);
  },
);

it("balances worker termination and URLs after 20 cancelled imports and a successful retry", async () => {
  const pool = workers();
  const bytes = new ArrayBuffer(16);
  pool.next("hold");
  for (let i = 0; i < 20; i++) {
    const controller = new AbortController();
    const result = importXlsx(bytes, { signal: controller.signal });
    controller.abort();
    await expect(result).rejects.toMatchObject({ code: "cancelled" });
  }
  pool.next("reply");
  expect((await importXlsx(bytes)).workbook.sheets[0].name).toBe("Recovered");
  expect(pool.started).toHaveLength(21);
  for (const instance of pool.started)
    expect(instance.terminate).toHaveBeenCalledOnce();
  expect(pool.revoke).toHaveBeenCalledTimes(21);
});

it("does not post if a host cancels during worker construction", async () => {
  const controller = new AbortController();
  const terminate = vi.fn(),
    post = vi.fn();
  vi.stubGlobal("__DATTAM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      constructor() {
        controller.abort();
      }
      terminate = terminate;
      onmessage!: (event: { data: unknown }) => void;
      postMessage() {
        post();
        this.onmessage({
          data: {
            sentAt: performance.timeOrigin + performance.now(),
            result: success,
          },
        });
      }
    },
  );
  const result = importXlsx(new ArrayBuffer(4), { signal: controller.signal });
  await expect(result).rejects.toMatchObject({ code: "cancelled" });
  expect(post).not.toHaveBeenCalled();
  expect(terminate).toHaveBeenCalledOnce();
});
