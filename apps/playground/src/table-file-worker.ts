import { exportXlsx, importXlsx } from "@dattam/xlsx";
import { inspectXlsx } from "@dattam/xlsx/inspect";
import { tableFileWorkload } from "./bench/table-files";

// Keep the optional codecs out of the memory-only measurement worker.
// Disposing this parent also stops any active file job it created.
self.onmessage = async ({ data }) => {
  try {
    self.postMessage(
      await tableFileWorkload(data.rows, data.dialect, {
        exportXlsx,
        importXlsx,
        inspectXlsx,
      }),
    );
  } catch {
    self.postMessage(null);
  }
};
