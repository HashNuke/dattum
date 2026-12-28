import { allVisible } from "./visibility.js";
import type { preservedXlsx } from "./preserve-output.js";
import type { Workbook } from "@dattum/core";
import type { XlsxDialect } from "./index.js";
import { runJob, type XlsxOptions } from "./job.js";

export { XlsxError, type XlsxOptions } from "./job.js";
declare const __DATTUM_PRESERVE_WORKER__: string;

/** A bounded reason to decline a copy. Use this key to choose localized
 * guidance. No source path, identifier, cell value or XML is included.
 *
 * - `edit` covers changes other than editing eligible existing literals in kind.
 * - `package` covers unreviewed parts, relationships, styles or shared strings.
 * - `workbook` covers unsupported options such as manual calculation or conflicting tab selections.
 * - `worksheet` covers ambiguous values or unsupported worksheet features.
 * - `formula` covers unsupported formula source, storage or saved results.
 * - `xml` covers markup or encoding outside the physical editing profile.
 * - `verification` means the output did not pass the final independent read.
 */
export type XlsxPreservationReason =
  | "package"
  | "workbook"
  | "worksheet"
  | "formula"
  | "edit"
  | "xml"
  | "verification";

/** Where to offer a correction to a refused text edit in the submitted snapshot.
 * Contains no file names, sheet names or cell contents. Discard on any new edit. */
export type XlsxTextIssue = Readonly<{
  /** Zero-based sheet ordinal in the submitted workbook. */
  sheetIndex: number;
  /** Zero-based worksheet row. */
  row: number;
  /** Zero-based worksheet column. */
  column: number;
  /** The first recognized problem. A caller must never silently trim the cell. */
  kind: "edgeSpace" | "character" | "length" | "type" | "empty";
}>;

/** A reviewed candidate for explicit user approval. The edited bytes may
 * retain private metadata from the supplied original, including comments in
 * the XML. Disclose the source and retained metadata before sharing. */
export type XlsxPreservedCopy = Readonly<{
  status: "ready";
  /** A new ZIP containing the original part names and edited uncompressed data. */
  bytes: ArrayBuffer;
  /** Vocabulary of the input and result. This does not establish an edition. */
  dialect: XlsxDialect;
  /** Number of changed numbers, booleans and plain text cells. */
  changedCells: number;
  /** Positive number of saved worksheet ranges whose original tags, positions
   * and cell bounds were verified in this copy. Omitted if no range was saved
   * or a worker predates the count. No declarations are added or corrected. */
  retainedSheetDimensions?: number;
  /** Present for shared text edits. Logical changes can require index repairs
   * on sheets with no edited values. Older workers may omit this summary. */
  sharedStrings?: Readonly<{
    /** Shared cells across the entire workbook, unchanged by the edit. */
    references: number;
    /** Distinct labels before editing. */
    originalEntries: number;
    /** Distinct labels in the new shared string table. */
    entries: number;
    /** Cells with a different stored index, including unchanged labels. */
    reindexedCells: number;
    /** Whether the shared string part itself has different bytes. */
    tableChanged: boolean;
  }>;
  /** Worksheets containing logical changes. Other sheets can lose caches or change indices. */
  editedSheets: number;
  /** Entries with new uncompressed contents, including recalculation requests. */
  changedParts: number;
  /** Entries verified to have byte-identical uncompressed contents. */
  retainedParts: number;
  /** Saved numeric results removed from formula cells across all worksheets. */
  removedCaches: number;
  /** Formulas are present and a full recalculation on open was requested.
   * Non-calculating viewers may show blanks until another app calculates. */
  recalculation: boolean;
  /** The approved Office file-location record is present in the copy. */
  sourceLocation: boolean;
  /** An Office worksheet, view or revision identifier was retained. */
  documentIds: boolean;
  /** Worker milliseconds to expand and decode the original. */
  decodeMs: number;
  /** Worker milliseconds to compare committed values and document features. */
  compareMs: number;
  /** Worker milliseconds to check physical markup, edit parts and compress. */
  rewriteMs: number;
  /** Worker milliseconds to reopen and compare the completed archive. */
  verifyMs: number;
}>;

/** An unchanged or refused request never returns partial workbook bytes.
 * All outcomes include milliseconds for worker reply transfer and scheduling.
 * A local refusal before starting the worker reports zero. */
export type XlsxPreservationResult = (
  | XlsxPreservedCopy
  | Readonly<{ status: "unchanged" }>
  | Readonly<{
      status: "refused";
      reason: XlsxPreservationReason;
      /** Available for a known text problem. A different refusal can have no location. */
      textIssue?: XlsxTextIssue;
    }>
) &
  Readonly<{ deliveryMs: number }>;

/**
 * Prepare an edited Strict or Transitional XLSX in an isolated browser worker.
 * Retains a narrow set of original workbook parts. Only changes to existing
 * finite numbers, booleans and plain text of the same type can be applied.
 * Use nonempty text without edge whitespace or control characters, except
 * for internal line feeds. Shared labels require a table of unique, fully referenced plain entries.
 * Rich text edits remain unavailable.
 * Any unsupported change refuses the whole request. No data-only fallback
 * or download occurs. The original buffer remains usable.
 *
 * @remarks
 * Pair the original with its own committed workbook. A different template
 * can have exactly the same imported values and different private metadata.
 * The worker cannot infer provenance. Discard results if the document,
 * revision or draft changes. Confirm retained metadata with the user.
 * Formula text stays in the file. The worker clears supported cached results
 * and requests recalculation on open. It does not evaluate formulas.
 * A saved worksheet range must match all physical cell records exactly. A
 * stale range or a declaration on an empty sheet can block the whole copy,
 * even when a different worksheet was edited. An unchanged result skips
 * this check and makes no preservation claim.
 * The original opening tab is retained even after navigating elsewhere.
 * A single window may specify in-range activeTab and firstSheet positions.
 * Matching worksheet views may reference window zero and set tabSelected.
 * Conflicting or grouped selections and richer view settings are refused.
 * A snapshot with hidden worksheets is refused before transfer.
 * Requires blob workers. No server, file upload or external lookup is used.
 *
 * @param original - The exact ArrayBuffer used to import this workbook.
 * @param workbook - The current committed snapshot derived from that import.
 * @param options - Optional abort signal and timeout in milliseconds, default 60000.
 * @throws XlsxError for unreadable input, limits, cancellation, timeout or worker failures.
 * @throws RangeError for a timeout outside 1 through 2147483647 milliseconds.
 * @example
 * ```ts
 * import { preparePreservedXlsx } from "@dattum/xlsx/preserve";
 * const result = await preparePreservedXlsx(original, editor.getWorkbook(), { signal });
 * if (result.status === "ready") {
 *   // Offer a separate download action after review and a freshness check.
 *   showReview(result);
 * } else if (result.status === "refused") {
 *   showReason(result.reason, result.textIssue);
 * }
 * ```
 */
export function preparePreservedXlsx(
  original: ArrayBuffer,
  workbook: Workbook,
  options: XlsxOptions = {},
): Promise<XlsxPreservationResult> {
  return runJob<
    Awaited<ReturnType<typeof preservedXlsx>> & { deliveryMs: number }
  >(
    () => __DATTUM_PRESERVE_WORKER__,
    { bytes: original, snapshot: workbook },
    options,
    // Check here too. Structured clone drops inherited and non-enumerable
    // properties and could otherwise turn a hidden worksheet into a visible one.
    () =>
      allVisible(workbook)
        ? undefined
        : { status: "refused", reason: "edit", deliveryMs: 0 },
  );
}
