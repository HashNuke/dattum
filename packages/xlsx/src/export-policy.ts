import { allVisible } from "./visibility.js";
import { pivotSourceCellLimit } from "./limit.js";
import type { Workbook } from "@dattum/core";
import { XlsxError } from "./job.js";
import type { PivotExport } from "./pivot-types.js";
import type { Vocabulary } from "./vocabulary.js";

/** Recheck the local ID against the worker's final roster. A stale target
 * must fail before serialization instead of opening the wrong worksheet. */
export function exportTab(book: Workbook, id?: string) {
  if (!allVisible(book))
    throw new XlsxError(
      "unsupported",
      "Cannot save hidden worksheets in a new file.",
    );
  if (id === undefined) return;
  if (typeof id === "string" && id.trim() && book.sheets.length <= 128) {
    const matches = book.sheets.filter((s) => s.id === id);
    if (matches.length === 1) return book.sheets.indexOf(matches[0]);
  }
  throw new XlsxError("invalid", "Choose one worksheet in this workbook.");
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
