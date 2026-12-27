import { inputFailure } from "./input-issue.js";
import type { PreservationJob } from "./job.js";
import { preservedXlsx } from "./preserve-output.js";

self.onmessage = async ({ data }: { data: PreservationJob }) => {
  try {
    const result = await preservedXlsx(
      new Uint8Array(data.bytes),
      data.snapshot,
    );
    self.postMessage(
      { result, sentAt: performance.timeOrigin + performance.now() },
      { transfer: result.status === "ready" ? [result.bytes] : [] },
    );
  } catch (error) {
    self.postMessage(inputFailure(error));
  }
};
