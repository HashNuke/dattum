import { runJob, type XlsxOptions } from "./job.js";
import { readReport, type ReportData, type XlsxInspection } from "./report.js";
export { XlsxError, type XlsxOptions } from "./job.js";
export type {
  XlsxPart,
  XlsxPartRole,
  XlsxOwner,
  XlsxConnection,
  XlsxInspection,
  XlsxZip64,
} from "./report.js";

declare const __DATTUM_INSPECT_WORKER__: string;

/** A local inventory with worker timing and approximate graph size. */
export type XlsxInspectionResult = XlsxInspection &
  Readonly<{
    /** Milliseconds spent expanding, hashing and indexing the package. */
    inspectMs: number;
    /** Milliseconds for postMessage, structured cloning and scheduling. */
    deliveryMs: number;
    /** Connection buffers plus two bytes per UTF-16 code unit for part labels,
     * digests and relationship IDs. Excludes object and transport overhead. */
    reportBytes: number;
  }>;

/**
 * Inspect a local XLSX in an independent worker without evaluating worksheets.
 * The caller retains the original buffer. Requires permission to run blob workers.
 * A valid ZIP with an unreadable package graph returns a partial file inventory.
 * Check status before using connections. An indexed package can still fail import.
 * No external target is fetched and no file is uploaded.
 * @throws XlsxError for invalid archives, timeouts, cancellation or worker failures.
 * @throws RangeError for a timeout outside 1 through 2147483647 milliseconds.
 * @example
 * ```ts
 * import { inspectXlsx } from "@dattum/xlsx/inspect";
 * const report = await inspectXlsx(await file.arrayBuffer(), { signal });
 * if (report.zip64) console.log(report.zip64.entries);
 * if (report.status === "indexed") {
 *   console.log(report.connections("package", "outgoing"));
 * }
 * ```
 */
export async function inspectXlsx(
  bytes: ArrayBuffer,
  options: XlsxOptions = {},
): Promise<XlsxInspectionResult> {
  const { report, inspectMs, deliveryMs, reportBytes } = await runJob<{
    report: ReportData;
    inspectMs: number;
    deliveryMs: number;
    reportBytes: number;
  }>(() => __DATTUM_INSPECT_WORKER__, { bytes }, options);
  return Object.freeze({
    ...readReport(report),
    inspectMs,
    deliveryMs,
    reportBytes,
  });
}
