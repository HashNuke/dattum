import { vi } from "vitest";
import type { WorkbookJob } from "./src/job.js";

/** Route serial test jobs through the worker entry with structured cloning
 * on both sides. A test may alter a copy in transit to verify worker checks.
 * Install once per test file and release with vi.unstubAllGlobals(). */
export async function installWriterWorker(
  transform: (job: WorkbookJob) => unknown = (job) => job,
) {
  const stub = {
    postMessage: vi.fn(),
    onmessage: undefined as
      undefined | ((event: { data: unknown }) => Promise<void>),
  };
  vi.stubGlobal("self", stub);
  vi.stubGlobal("__DATTUM_WORKER__", "");
  const dispose = vi.fn();
  vi.stubGlobal(
    "Worker",
    class {
      terminate = dispose;
      onmessage!: (e: { data: unknown }) => void;
      postMessage(job: WorkbookJob) {
        stub.postMessage.mockImplementationOnce((result: unknown) =>
          this.onmessage({ data: structuredClone(result) }),
        );
        void stub.onmessage!({ data: transform(structuredClone(job)) });
      }
    },
  );
  await import("./src/worker.js");
  return dispose;
}
