import type { Workbook } from "@dattam/core";
import { XlsxError } from "./job.js";
import type { PivotExport } from "./pivot-types.js";
import type { Vocabulary } from "./vocabulary.js";

/** Copy only the requested report fields. Structured clone skips inherited
 * and non-enumerable filters, which can otherwise turn a filtered request
 * into an export of all records. Repeat these checks in the worker. */
export function exportPivot(
  mode: "data-only" | "formatted",
  pivot: PivotExport | undefined,
): PivotExport | undefined {
  if (pivot === undefined) return;
  if (mode !== "formatted" || !pivot)
    throw new XlsxError("invalid", "A pivot requires formatted export");
  const { source, sheetId, revision, definition } = pivot;
  if (
    typeof source !== "string" ||
    typeof sheetId !== "string" ||
    !Number.isSafeInteger(revision) ||
    !definition ||
    typeof definition !== "object"
  )
    throw new XlsxError("invalid", "Invalid pivot request");
  const { row, column, value, aggregate, filter } = definition;
  if (filter !== undefined || aggregate !== "sum")
    throw new XlsxError("unsupported", "Unsupported pivot filter or aggregate");
  if (
    typeof row !== "string" ||
    typeof column !== "string" ||
    typeof value !== "string"
  )
    throw new XlsxError("invalid", "Invalid pivot fields");
  return {
    source,
    sheetId,
    revision,
    definition: { row, column, value, aggregate },
  };
}

/** Validate the requested vocabulary before launching a worker or writing bytes. */
export function exportDialect(
  dialect: Vocabulary["dialect"] | undefined,
  book: Workbook,
  mode: "data-only" | "formatted",
) {
  if (mode !== "data-only" && mode !== "formatted")
    throw new XlsxError("invalid", "Invalid XLSX export mode");
  if (dialect === undefined || dialect === "transitional")
    return "transitional";
  if (dialect !== "strict")
    throw new XlsxError("invalid", "Invalid XLSX dialect");
  if (book.tables?.length && mode !== "formatted")
    throw new XlsxError("unsupported", "Use formatted export for tables");
  return dialect;
}
