import * as clear from "./bench/worksheet-clear";
import { expect, it, vi } from "vitest";
it("replies when an asynchronous measurement fails", async () => {
  const postMessage = vi.fn();
  const worker = {
    postMessage,
    onmessage: vi.fn<(event: MessageEvent) => Promise<void>>(),
  };
  vi.stubGlobal("self", worker);
  const failure = vi
    .spyOn(clear, "clearWorkload")
    .mockRejectedValueOnce(Error("Calculation failed"));
  try {
    await import("./data-worker");
    await worker.onmessage(
      new MessageEvent("message", { data: { kind: "clear", rows: 50000 } }),
    );
    expect(failure).toHaveBeenCalledOnce();
    expect(postMessage).toHaveBeenCalledWith(null);
    await worker.onmessage(
      new MessageEvent("message", { data: { kind: "toString", rows: 50000 } }),
    );
    expect(postMessage).toHaveBeenCalledTimes(2);
    expect(postMessage).toHaveBeenLastCalledWith(null);
  } finally {
    failure.mockRestore();
    vi.unstubAllGlobals();
  }
});
