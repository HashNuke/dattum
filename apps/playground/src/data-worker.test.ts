import { expect, it, vi } from "vitest";
it("replies when an asynchronous measurement fails", async () => {
  const postMessage = vi.fn();
  const worker = {
    postMessage,
    onmessage: vi.fn<(event: MessageEvent) => Promise<void>>(),
  };
  vi.stubGlobal("self", worker);
  try {
    await import("./data-worker");
    await worker.onmessage(
      new MessageEvent("message", { data: { kind: "clear", rows: 0 } }),
    );
    expect(postMessage).toHaveBeenCalledWith(null);
  } finally {
    vi.unstubAllGlobals();
  }
});
