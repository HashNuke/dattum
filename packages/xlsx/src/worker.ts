import type { Workbook } from "@dattam/core";
import { decodeXlsx } from "./import.js";
import { encodeXlsx } from "./export.js";

self.onmessage = async ({
  data,
}: {
  data: { bytes: ArrayBuffer } | { workbook: Workbook };
}) => {
  try {
    if ("workbook" in data) {
      const bytes = encodeXlsx(data.workbook);
      self.postMessage({ result: bytes.buffer }, { transfer: [bytes.buffer] });
    } else {
      const start = performance.now();
      const result = await decodeXlsx(new Uint8Array(data.bytes));
      self.postMessage({
        sentAt: performance.timeOrigin + performance.now(),
        result: { ...result, decodeMs: performance.now() - start },
      });
    }
  } catch (error) {
    self.postMessage({
      error: error instanceof Error ? error.message : "Invalid XLSX",
    });
  }
};
