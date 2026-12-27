import type { Workbook } from "@dattam/core";
import { XlsxError } from "./job.js";
import type { Vocabulary } from "./vocabulary.js";

/** Called before allocating a worker and again after structured cloning.
 * Reject unsupported nested writers before producing any bytes. */
export function exportDialect(
  dialect: Vocabulary["dialect"] | undefined,
  book: Workbook,
  mode: "data-only" | "formatted",
  pivot: boolean,
) {
  if (mode !== "data-only" && mode !== "formatted")
    throw new XlsxError("invalid", "Invalid XLSX export mode");
  if (dialect === undefined || dialect === "transitional")
    return "transitional";
  if (dialect !== "strict")
    throw new XlsxError("invalid", "Invalid XLSX dialect");
  if (mode === "formatted" || book.tables?.length || pivot)
    throw new XlsxError(
      "unsupported",
      "Strict export currently requires data-only sheets without tables or pivot reports.",
    );
  return dialect;
}
