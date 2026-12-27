import type { ExportSettings } from "./worksheet-roster.js";
import type { XlsxDialect } from "./index.js";
import type { PivotExport } from "./pivot-types.js";
import type { Workbook } from "@dattum/core";
import { inputLimit } from "./limit.js";
/** A local workbook job failure. Cancellation and timeout always terminate the worker. */
export class XlsxError extends Error {
  constructor(
    readonly code:
      | "cancelled"
      | "timeout"
      | "limit"
      | "invalid"
      | "worker"
      | "conflict"
      | "unsupported"
      | "protected"
      | "corrupt",
    message: string,
  ) {
    super(message);
    this.name = "XlsxError";
  }
}

/** Per-job cancellation and wall-clock deadline. Timeout defaults to 60 seconds. */
export type XlsxOptions = { signal?: AbortSignal; timeoutMs?: number };
function spawn(source: string) {
  const url = URL.createObjectURL(
    new Blob([source], { type: "text/javascript" }),
  );
  try {
    return new Worker(url);
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** Preservation needs both an owned copy of the input and a synchronous
 * structured clone of the committed document. */
export type PreservationJob = { bytes: ArrayBuffer; snapshot: Workbook };

/** Single structured-clone contract shared by caller and worker. */
export type WorkbookJob =
  | { bytes: ArrayBuffer; includeHiddenSheets?: boolean }
  | (ExportSettings & {
      workbook: Workbook;
      review: boolean;
      manifest: string;
      mode: "data-only" | "formatted";
      dialect: XlsxDialect;
      activeSheetId?: string | undefined;
      pivot?: PivotExport;
    });

export async function runJob<T>(
  workerSource: () => string,
  job: WorkbookJob | PreservationJob,
  { signal, timeoutMs = 60000 }: XlsxOptions,
  beforeClone?: () => T | undefined,
): Promise<T> {
  if (!Number.isInteger(timeoutMs) || timeoutMs < 1 || timeoutMs > 2147483647)
    throw new RangeError("Invalid timeout");
  const cancelled = () =>
    new XlsxError("cancelled", "Workbook operation cancelled");
  if (signal?.aborted) throw cancelled();
  if ("bytes" in job) {
    // The intrinsic accepts buffers created in a host frame and bypasses
    // overridden size getters. Array views and shared buffers are not inputs.
    let length: number;
    try {
      length = Object.getOwnPropertyDescriptor(
        ArrayBuffer.prototype,
        "byteLength",
      )!.get!.call(job.bytes);
    } catch {
      throw new XlsxError("invalid", "Expected a workbook buffer");
    }
    if (length > inputLimit)
      throw new XlsxError("limit", "Workbook exceeds 32 MiB");
  }
  const refused = beforeClone?.();
  if (refused !== undefined) return refused;
  let worker: Worker;
  try {
    worker = spawn(workerSource());
  } catch {
    throw new XlsxError("worker", "Cannot start the XLSX worker");
  }
  let abort: () => void;
  let timer: ReturnType<typeof setTimeout>;
  try {
    const result = await new Promise<T>((resolve, reject) => {
      abort = () => reject(cancelled());
      signal?.addEventListener("abort", abort, { once: true });
      // A host can wrap Worker and cancel while constructing it. Abort
      // listeners do not receive events dispatched before registration.
      if (signal?.aborted) return abort();
      timer = setTimeout(
        () => reject(new XlsxError("timeout", "Workbook operation timed out")),
        timeoutMs,
      );
      worker.onerror = worker.onmessageerror = () =>
        reject(new XlsxError("worker", "XLSX worker failed"));
      worker.onmessage = ({ data }) => {
        if (data.error)
          reject(new XlsxError(data.code ?? "invalid", data.error));
        else if ("bytes" in job) {
          const deliveryMs = Math.max(
            0,
            performance.timeOrigin + performance.now() - data.sentAt,
          );
          resolve({ ...data.result, deliveryMs });
        } else resolve(data.result);
      };
      if ("workbook" in job) {
        try {
          worker.postMessage(job);
        } catch {
          throw new XlsxError("worker", "Cannot transfer workbook to worker");
        }
        return;
      }
      let copy: ArrayBuffer;
      try {
        // An ArrayBuffer subclass can override slice allocation via species.
        // Transfer an owned, exact-length copy regardless of its constructor.
        copy = new Uint8Array(new Uint8Array(job.bytes)).buffer;
      } catch {
        throw new XlsxError("invalid", "Cannot read workbook buffer");
      }
      try {
        worker.postMessage({ ...job, bytes: copy }, [copy]);
      } catch {
        throw new XlsxError("worker", "Cannot transfer workbook to worker");
      }
    });
    return result;
  } finally {
    clearTimeout(timer!);
    signal?.removeEventListener("abort", abort!);
    worker.onmessage = worker.onerror = worker.onmessageerror = null;
    worker.terminate();
  }
}
