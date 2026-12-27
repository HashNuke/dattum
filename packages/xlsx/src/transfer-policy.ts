import { pivotSourceCellLimit } from "./limit.js";
import type { Workbook } from "@dattum/core";
import { XlsxError } from "./job.js";
import type { PivotExport } from "./pivot-types.js";
import type { Vocabulary } from "./vocabulary.js";

/** Copy only the layout supported by the reader and writer. In particular
 * no nested mutable filter can outlive the transfer. */
export function pivotFields(definition: PivotExport["definition"]) {
  if (!definition || typeof definition !== "object")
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
  return { row, column, value, aggregate } as const;
}

/** Copy only the requested report fields. Structured clone skips inherited
 * and non-enumerable filters, which can otherwise turn a filtered request
 * into an export of all records. Repeat these checks in the worker. */
export function exportPivot(
  book: Workbook,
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
    !Number.isSafeInteger(revision)
  )
    throw new XlsxError("invalid", "Invalid pivot request");
  const fields = pivotFields(definition);
  // Reject large reports before copying the source to a worker. Perform
  // the same check on its own snapshot, even for direct serialization.
  const table = book.tables?.find((t) => t.name === source);
  if (table && (table.rows - 1) * table.columns > pivotSourceCellLimit)
    throw new XlsxError(
      "limit",
      "PivotTable export supports up to 50,000 source cells, excluding headers.",
    );
  return {
    source,
    sheetId,
    revision,
    definition: fields,
  };
}

/** Reject an absent or unknown vocabulary after a worker transfer.
 * Only the caller creating a new file can rely on a default. */
export function checkedDialect(dialect: Vocabulary["dialect"]) {
  if (dialect !== "transitional" && dialect !== "strict")
    throw new XlsxError("invalid", "Invalid XLSX dialect");
  return dialect;
}

/** Validate the requested vocabulary before launching a worker or writing bytes. */
export function exportDialect(
  dialect: Vocabulary["dialect"] | undefined,
  book: Workbook,
  mode: "data-only" | "formatted",
) {
  if (mode !== "data-only" && mode !== "formatted")
    throw new XlsxError("invalid", "Invalid XLSX export mode");
  const target = checkedDialect(
    dialect === undefined ? "transitional" : dialect,
  );
  if (target === "strict" && book.tables?.length && mode !== "formatted")
    throw new XlsxError("unsupported", "Use formatted export for tables");
  return target;
}
