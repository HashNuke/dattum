import { createWorkbook, storedCells, type Workbook } from "@dattam/core";
import { inputLimit } from "./archive.js";
export { inputLimit };
declare const __DATTAM_WORKER__: string;

/** A local workbook job failure. Cancellation and timeout always terminate the worker. */
export class XlsxError extends Error {
  constructor(
    readonly code: "cancelled" | "timeout" | "limit" | "invalid" | "worker",
    message: string,
  ) {
    super(message);
    this.name = "XlsxError";
  }
}

/** Per-job cancellation and wall-clock deadline. Timeout defaults to 60 seconds. */
export type XlsxOptions = { signal?: AbortSignal; timeoutMs?: number };
/** Import result. Retain the loss report with the document for subsequent downloads. */
export type XlsxImport = Readonly<{
  workbook: Workbook;
  warnings: readonly string[];
  blocked: readonly string[];
  decodeMs: number;
}>;

function spawn() {
  const url = URL.createObjectURL(
    new Blob([__DATTAM_WORKER__], { type: "text/javascript" }),
  );
  try {
    return new Worker(url);
  } finally {
    URL.revokeObjectURL(url);
  }
}

/**
 * Open local XLSX bytes in a dedicated browser worker. The caller retains the original buffer.
 * Requires permission to run blob workers. No files are fetched or uploaded.
 * @throws XlsxError on invalid input, cancellation, timeout or worker failure.
 * @throws RangeError for a timeout outside 1 through 2147483647 milliseconds.
 * @example
 * ```ts
 * const result = await importXlsx(await file.arrayBuffer(), { signal });
 * console.log(result.workbook.sheets.map(sheet => sheet.name));
 * ```
 */
export async function importXlsx(
  bytes: ArrayBuffer,
  { signal, timeoutMs = 60000 }: XlsxOptions = {},
): Promise<XlsxImport> {
  if (bytes.byteLength > inputLimit)
    throw new XlsxError("limit", "Workbook exceeds 32 MiB");
  if (!Number.isInteger(timeoutMs) || timeoutMs < 1 || timeoutMs > 2147483647)
    throw new RangeError("Invalid timeout");
  const cancelled = () => new XlsxError("cancelled", "Import cancelled");
  if (signal?.aborted) throw cancelled();
  let worker: Worker;
  try {
    worker = spawn();
  } catch {
    throw new XlsxError("worker", "Cannot start the XLSX worker");
  }
  let abort: () => void;
  let timer: ReturnType<typeof setTimeout>;
  try {
    const result = await new Promise<XlsxImport>((resolve, reject) => {
      abort = () => reject(cancelled());
      signal?.addEventListener("abort", abort, { once: true });
      timer = setTimeout(
        () => reject(new XlsxError("timeout", "Workbook import timed out")),
        timeoutMs,
      );
      worker.onerror = worker.onmessageerror = () =>
        reject(new XlsxError("worker", "XLSX worker failed"));
      worker.onmessage = ({ data }) => {
        if (data.error) reject(new XlsxError("invalid", data.error));
        else resolve({ ...data.result, decodeMs: data.decodeMs });
      };
      let copy: ArrayBuffer;
      try {
        copy = bytes.slice(0);
      } catch {
        throw new XlsxError("invalid", "Cannot read workbook buffer");
      }
      try {
        worker.postMessage({ bytes: copy }, [copy]);
      } catch {
        throw new XlsxError("worker", "Cannot transfer workbook to worker");
      }
    });
    // Structured clone removes property descriptors. Reestablish immutable snapshots
    // before sharing the document with subscribers.
    const { workbook } = result;
    return Object.freeze({
      ...result,
      warnings: Object.freeze(result.warnings),
      blocked: Object.freeze(result.blocked),
      workbook: createWorkbook(
        workbook.sheets.map((sheet) => ({
          ...sheet,
          cells: storedCells(sheet),
        })),
        workbook.dateSystem,
      ),
    });
  } finally {
    clearTimeout(timer!);
    signal?.removeEventListener("abort", abort!);
    worker.onmessage = null;
    worker.terminate();
  }
}
