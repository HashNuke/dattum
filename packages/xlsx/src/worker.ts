import { InputIssue } from "./input-issue.js";
import type { PivotExport } from "./pivot-types.js";
import type { Workbook } from "@dattam/core";
import { decodeXlsx } from "./import.js";
import { encodeXlsx } from "./export.js";

self.onmessage = async ({
  data,
}: {
  data:
    | { bytes: ArrayBuffer }
    | {
        workbook: Workbook;
        mode: "data-only" | "formatted";
        pivot?: PivotExport;
      };
}) => {
  try {
    if ("workbook" in data) {
      const bytes = encodeXlsx(data.workbook, data.mode, data.pivot);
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
      code:
        error instanceof InputIssue
          ? error.code
          : "bytes" in data
            ? "corrupt"
            : "invalid",
      error: error instanceof Error ? error.message : "Invalid XLSX",
    });
  }
};
