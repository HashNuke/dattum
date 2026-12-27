import { exportSettings } from "./worksheet-roster.js";
import { inputFailure } from "./input-issue.js";
import { XlsxError, type WorkbookJob } from "./job.js";
import { decodeXlsx } from "./import.js";
import { encodeXlsx, reviewExport } from "./export.js";

self.onmessage = async ({ data }: { data: WorkbookJob }) => {
  try {
    if ("workbook" in data) {
      const settings = exportSettings(data);
      if (
        (data.mode !== "data-only" &&
          !(data.mode === "formatted" && settings.source === "new")) ||
        typeof data.review !== "boolean" ||
        data.dialect === undefined
      )
        throw new XlsxError("invalid", "Missing or invalid export settings.");
      const request = { ...settings, manifest: data.manifest };
      if (data.review) {
        const result = reviewExport(
          data.workbook,
          data.mode,
          data.pivot,
          data.dialect,
          data.activeSheetId,
          request,
        );
        self.postMessage({ result });
        return;
      }
      const bytes = encodeXlsx(
        data.workbook,
        data.mode,
        data.pivot,
        data.dialect,
        data.activeSheetId,
        request,
      );
      self.postMessage({ result: bytes.buffer }, { transfer: [bytes.buffer] });
    } else {
      const start = performance.now();
      const result = await decodeXlsx(
        new Uint8Array(data.bytes),
        data.includeHiddenSheets,
      );
      self.postMessage({
        sentAt: performance.timeOrigin + performance.now(),
        result: { ...result, decodeMs: performance.now() - start },
      });
    }
  } catch (error) {
    self.postMessage(
      "bytes" in data
        ? inputFailure(error)
        : {
            code: error instanceof XlsxError ? error.code : "invalid",
            error: error instanceof Error ? error.message : "Invalid XLSX",
          },
    );
  }
};
