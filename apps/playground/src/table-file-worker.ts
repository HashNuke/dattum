import {
  exportXlsx,
  importXlsx,
  pivotSourceCellLimit,
  XlsxError,
} from "@dattam/xlsx";
import { inspectXlsx } from "@dattam/xlsx/inspect";
import { tableFileWorkload } from "./bench/table-files";
import { pivotFileWorkload } from "./bench/pivot-files";

// Keep the optional codecs out of the memory-only measurement worker.
// Disposing this parent also stops any active file job it created.
self.onmessage = async ({ data }) => {
  const codec = {
    exportXlsx,
    importXlsx,
    inspectXlsx,
    pivotSourceCellLimit,
    XlsxError,
  } as const;
  try {
    const workload =
      data.kind === "pivot" ? pivotFileWorkload : tableFileWorkload;
    self.postMessage(await workload(data.rows, data.dialect, codec));
  } catch {
    self.postMessage(null);
  }
};
