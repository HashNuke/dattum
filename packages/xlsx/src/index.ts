import type { XlsxObservedPart } from "./part-types.js";
export type { XlsxObservedPart } from "./part-types.js";
import type { ImportedPivot, PivotExport } from "./pivot-types.js";
export type { ImportedPivot, PivotExport } from "./pivot-types.js";
import {
  createSpreadsheet,
  createWorkbook,
  storedCells,
  type Workbook,
} from "@dattam/core";
import { inputLimit } from "./archive.js";
export { inputLimit };
declare const __DATTAM_WORKER__: string;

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
/** A vocabulary observed in the package or chosen explicitly for a new file.
 * Matching a vocabulary establishes neither an edition nor conformance. */
export type XlsxDialect = "strict" | "transitional";

/** Import result. Retain the loss report with the document for subsequent downloads. */
export type XlsxImport = Readonly<{
  /** Observed from the officeDocument relationship and consumed markup. */
  dialect: XlsxDialect;
  /** Explicit workbook conformance or undeclared when the attribute was omitted. */
  declaration: XlsxDialect | "undeclared";
  /** A markup namespace alone cannot identify the standards edition. */
  edition: "unknown";
  /** Workbook, worksheets, styles and strings reached through package relationships. */
  observedParts: readonly XlsxObservedPart[];
  workbook: Workbook;
  /** Verified local sum report, if available. */
  pivot?: ImportedPivot;
  warnings: readonly string[];
  blocked: readonly string[];
  decodeMs: number;
  /** Worker reply transit including structured cloning and main-thread scheduling. */
  deliveryMs: number;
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
 * @throws XlsxError for conflicting profile metadata, unsupported constructs,
 * corrupt input, resource limits, cancellation, timeout or a worker failure.
 * @throws RangeError for a timeout outside 1 through 2147483647 milliseconds.
 * @example
 * ```ts
 * const result = await importXlsx(await file.arrayBuffer(), { signal });
 * console.log(result.dialect, result.workbook.sheets.map(sheet => sheet.name));
 * ```
 */
export async function importXlsx(
  bytes: ArrayBuffer,
  { signal, timeoutMs = 60000 }: XlsxOptions = {},
): Promise<XlsxImport> {
  if (bytes.byteLength > inputLimit)
    throw new XlsxError("limit", "Workbook exceeds 32 MiB");
  const result = await runJob<XlsxImport>({ bytes }, { signal, timeoutMs });
  // Structured clone removes property descriptors. Reestablish immutable snapshots
  // before sharing the document with subscribers.
  const { workbook } = result;
  return Object.freeze({
    ...result,
    observedParts: Object.freeze(
      result.observedParts.map((part) => Object.freeze(part)),
    ),
    pivot:
      result.pivot &&
      Object.freeze({
        ...result.pivot,
        definition: Object.freeze(result.pivot.definition),
      }),
    warnings: Object.freeze(result.warnings),
    blocked: Object.freeze(result.blocked),
    workbook: workbook.tables?.length
      ? createSpreadsheet({ workbook }).getWorkbook()
      : createWorkbook(
          workbook.sheets.map((sheet) => ({
            ...sheet,
            cells: storedCells(sheet),
          })),
          workbook.dateSystem,
          workbook.formats,
        ),
  });
}

/** Pass importXlsx blocked reasons for data-only copies. Formatted export requires an explicit declaration of a newly authored source. */
export type ExportOptions = XlsxOptions & {
  blocked: readonly string[];
} & (
    | { mode: "data-only" }
    | {
        mode: "formatted";
        source: "new";
        /** Optional editable report rebuilt in the worker. */ pivot?: PivotExport;
      }
  );

/**
 * Write a fresh XLSX package with literal values, supported arithmetic and local single-range SUM formulas.
 * Formatted mode includes supported numeric and visual styles, merges, approximate column widths and fresh local tables with optional product columns. Data-only drops styles. Both omit other metadata and caches. Use original bytes for an unchanged download.
 * @throws XlsxError for blocked, unsupported or cancelled jobs. Invalid timeouts throw RangeError.
 * @example
 * ```ts
 * const bytes = await exportXlsx(editor.getWorkbook(), {
 *   mode: "data-only", blocked: imported.blocked
 * });
 * ```
 */
export async function exportXlsx(
  workbook: Workbook,
  options: ExportOptions,
): Promise<ArrayBuffer> {
  const mode = options?.mode,
    blocked = options?.blocked;
  if (
    (mode !== "data-only" &&
      !(mode === "formatted" && options.source === "new")) ||
    !Array.isArray(blocked) ||
    blocked.length
  )
    throw new XlsxError("invalid", "Export must be explicitly permitted");
  return runJob<ArrayBuffer>(
    { workbook, mode, pivot: mode === "formatted" ? options.pivot : undefined },
    options,
  );
}

async function runJob<T>(
  job:
    | { bytes: ArrayBuffer }
    | {
        workbook: Workbook;
        mode: "data-only" | "formatted";
        pivot?: PivotExport;
      },
  { signal, timeoutMs = 60000 }: XlsxOptions,
): Promise<T> {
  if (!Number.isInteger(timeoutMs) || timeoutMs < 1 || timeoutMs > 2147483647)
    throw new RangeError("Invalid timeout");
  const cancelled = () =>
    new XlsxError("cancelled", "Workbook operation cancelled");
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
    const result = await new Promise<T>((resolve, reject) => {
      abort = () => reject(cancelled());
      signal?.addEventListener("abort", abort, { once: true });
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
        copy = job.bytes.slice(0);
      } catch {
        throw new XlsxError("invalid", "Cannot read workbook buffer");
      }
      try {
        worker.postMessage({ bytes: copy }, [copy]);
      } catch {
        throw new XlsxError("worker", "Cannot transfer workbook to worker");
      }
    });
    return result;
  } finally {
    clearTimeout(timer!);
    signal?.removeEventListener("abort", abort!);
    worker.onmessage = null;
    worker.terminate();
  }
}
