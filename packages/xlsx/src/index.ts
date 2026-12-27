import type { XlsxSheetDimension } from "./dimensions.js";
export type {
  XlsxDimensionDeclaration,
  XlsxSheetDimension,
} from "./dimensions.js";
import { restoreDimensions } from "./restore-dimensions.js";
import {
  checkImportRoster,
  booleanOption,
  exportSettings,
  exportRoster,
} from "./worksheet-roster.js";
import { restorable } from "./restore.js";
export { createRestorableXlsx } from "./restore.js";
import {
  checkedDialect,
  pivotFields,
  exportDialect,
  exportPivot,
} from "./transfer-policy.js";
import type { XlsxCompatibility, XlsxObservedPart } from "./part-types.js";
export type {
  XlsxCompatibility,
  XlsxCompatibilityPart,
  XlsxObservedPart,
} from "./part-types.js";
import type { ImportedPivot, PivotExport } from "./pivot-types.js";
export type { ImportedPivot, PivotExport } from "./pivot-types.js";
import { restoreWorkbook, type Workbook } from "@dattum/core";
export { inputLimit, pivotSourceCellLimit } from "./limit.js";
declare const __DATTUM_WORKER__: string;
// Both operations must refer to one bundled worker program.
const codecSource = () => __DATTUM_WORKER__;

import {
  runJob,
  XlsxError,
  type XlsxOptions,
  type WorkbookJob,
} from "./job.js";
export { XlsxError, type XlsxOptions } from "./job.js";

/** A vocabulary observed in the package or chosen explicitly for a new file.
 * Matching a vocabulary establishes neither an edition nor conformance. */
export type XlsxDialect = "strict" | "transitional";

/** Options for reading a local file. Export and inspection have separate policies. */
export type ImportOptions = XlsxOptions & {
  /** Keep hidden and veryHidden worksheets in the full workbook. Defaults
   * to false, which refuses these files. Supply it as an own enumerable
   * data property. Pass true only when the host uses
   * visibleSheets or worksheetTabs for navigation and can warn about hidden
   * content before sharing the original. Visibility does not restrict reads.
   * Copies with edits are unavailable for these workbooks.
   */
  includeHiddenSheets?: boolean | undefined;
};

/** Import result. Retain the loss report with the document for subsequent downloads. */
export type XlsxImport = Readonly<{
  /** Observed from the officeDocument relationship and consumed markup. */
  dialect: XlsxDialect;
  /** Explicit workbook conformance or undeclared when the attribute was omitted. */
  declaration: XlsxDialect | "undeclared";
  /** A markup namespace alone cannot identify the standards edition. */
  edition: "unknown";
  /** Workbook, worksheets, styles, strings, tables and pivot parts reached
   * through package relationships. A shared path can occur more than once.
   * For example, the workbook and report reference the same cache.
   * Identify each relationship by owner and id. */
  observedParts: readonly XlsxObservedPart[];
  /** Original saved ranges and explicit cell bounds in worksheet order.
   * Includes the coordinates of hidden worksheets. Match by ID and present
   * only the active visible sheet. Older adapters may omit the report.
   * Never size a grid from this hint or treat it as a live selection.
   * @example
   * ```ts
   * const report = result.sheetDimensions?.find(item => item.sheetId === visibleSheetId);
   * if (report?.outside) console.log(report.outside.address);
   * ```
   */
  sheetDimensions?: readonly XlsxSheetDimension[];
  /** A bounded summary when the reader chose or omitted compatibility
   * content. Other consumers with different capabilities can show different
   * values. Keep the original file to retain all representations. */
  compatibility?: XlsxCompatibility;
  /** The full roster in file order. When the original has hidden sheets,
   * sourceHiddenSheets records their counts by visibility state. Retain
   * these counts when saving a snapshot, even after showing all tabs. */
  workbook: Workbook;
  /** Opening worksheet from the first workbook window, resolved to a local
   * ID in this workbook. If omitted, start on its first visible sheet. Translate
   * this ID if you assign new identities. Activation is a view operation. */
  activeSheetId?: string;
  /** Primary limitation of the saved view. Invalid positions and hidden
   * tabs fall back to the first visible sheet. Only one window and one selected tab are
   * displayed. See warnings for all applicable messages. */
  openingIssue?: "invalid" | "hidden" | "multiple" | "selection";
  /** Verified local sum report, if available. */
  pivot?: ImportedPivot;
  /** Human-readable limitations, including Office metadata omitted from
   * data-only downloads. Present these before asking for confirmation. */
  warnings: readonly string[];
  /** All reasons preventing a data-only download, including omitted parts
   * beyond the detail limit. Pass this list unchanged to exportXlsx. */
  blocked: readonly string[];
  decodeMs: number;
  /** Worker reply transit including structured cloning and main-thread scheduling. */
  deliveryMs: number;
}>;

/**
 * Open local XLSX bytes in a dedicated browser worker. The caller retains the original buffer.
 * Requires permission to run blob workers. No files are fetched or uploaded.
 * @throws XlsxError for conflicting profile metadata, unsupported constructs,
 * corrupt input, resource limits, non-boolean hidden-sheet options, cancellation,
 * timeout or a worker failure.
 * @throws RangeError for a timeout outside 1 through 2147483647 milliseconds.
 * @example
 * ```ts
 * import { createWorkbookEditor, createWorkbookPresenter } from "@dattum/core";
 * const result = await importXlsx(await file.arrayBuffer(), { signal, includeHiddenSheets: true });
 * const presenter = createWorkbookPresenter(createWorkbookEditor(result.workbook));
 * if (result.activeSheetId !== undefined) presenter.activate(result.activeSheetId);
 * // Mount the view here. Dispose the presenter when the view is released.
 * ```
 */
export async function importXlsx(
  bytes: ArrayBuffer,
  options: ImportOptions = {},
): Promise<XlsxImport> {
  const includeHiddenSheets = booleanOption(options, "includeHiddenSheets");
  const { signal, timeoutMs = 60000 } = options;
  const result = await runJob<XlsxImport>(
    codecSource,
    { bytes, includeHiddenSheets },
    { signal, timeoutMs },
  );
  // Structured clone removes property descriptors. Reestablish immutable snapshots
  // before sharing the document with subscribers.
  if (signal?.aborted)
    throw new XlsxError("cancelled", "Workbook operation cancelled");
  const { workbook, compatibility } = result;
  checkImportRoster(result, includeHiddenSheets);
  if (
    result.declaration !== "undeclared" &&
    result.declaration !== result.dialect
  )
    throw new XlsxError(
      "invalid",
      "Workbook conformance disagrees with its dialect",
    );
  const restored = restoreWorkbook(workbook);
  const opened: XlsxImport = Object.freeze({
    ...result,
    dialect: checkedDialect(result.dialect),
    observedParts: Object.freeze(
      result.observedParts.map((part) => Object.freeze(part)),
    ),
    ...(compatibility && {
      compatibility: Object.freeze({
        ...compatibility,
        parts: Object.freeze(
          compatibility.parts.map((part) => Object.freeze(part)),
        ),
      }),
    }),
    pivot:
      result.pivot &&
      Object.freeze({
        ...result.pivot,
        definition: Object.freeze(pivotFields(result.pivot.definition)),
      }),
    warnings: Object.freeze(result.warnings),
    blocked: Object.freeze(result.blocked),
    // A worker transfer loses object identity and freezes. Use the same
    // ownership boundary for tables, source counts and ordinary snapshots.
    workbook: restored,
    ...(result.sheetDimensions !== undefined && {
      sheetDimensions: restoreDimensions(result.sheetDimensions, restored),
    }),
  });
  if (includeHiddenSheets) restorable.add(opened);
  return opened;
}

/** Pass importXlsx blocked reasons for data-only copies. Formatted export requires an explicit declaration of a newly authored source. */
export type ExportOptions = XlsxOptions & {
  /** Worksheet to select when the new file opens. Capture the ID and
   * workbook from the same presenter snapshot. Omit for a default view.
   * With hidden sheets the default selects the first visible tab. An ID that
   * does not identify exactly one visible sheet rejects with "invalid". */
  activeSheetId?: string | undefined;
  /** Derive a saved worksheet range from the cells written to each new sheet.
   * Defaults to false. Empty sheets, merges and whole-axis styles omit it.
   * Supply a boolean as an own enumerable data property. Values of other types
   * fail with "invalid", and accessors or inherited settings with "unsupported".
   * This option never changes an original file or enables an edited copy. */
  includeSheetDimensions?: boolean | undefined;
  /** Target vocabulary. Defaults to Transitional. Both targets support
   * the local table and pivot subset. A failed request never changes dialect. */
  dialect?: XlsxDialect;
  /** Supply all reasons returned by the importer. Any entry blocks the copy. */
  blocked: readonly string[];
} & (
    | {
        mode: "data-only";
        source?: undefined;
        includeHiddenSheets?: false | undefined;
      }
    | ({
        /** Assert that this is a newly authored workbook. */
        source: "new";
        /** Include hidden and very hidden worksheets. Defaults to false.
         * Obtain confirmation before sharing. All recipients can read them. */
        includeHiddenSheets?: boolean | undefined;
      } & (
        | { mode: "data-only" }
        | {
            mode: "formatted";
            /** Optional editable report rebuilt in the worker. */ pivot?: PivotExport;
          }
      ))
  );

function exportJob(
  workbook: Workbook,
  options: ExportOptions,
  review: boolean,
): Extract<WorkbookJob, { workbook: Workbook }> {
  const settings = exportSettings(options);
  const { mode, blocked, activeSheetId } = options;
  if (
    (mode === "formatted" && settings.source !== "new") ||
    !Array.isArray(blocked) ||
    blocked.length
  )
    throw new XlsxError("invalid", "Export must be explicitly permitted");
  const dialect = exportDialect(options.dialect, workbook, mode);
  const request = "pivot" in options ? options.pivot : undefined;
  const { manifest } = exportRoster(
    workbook,
    activeSheetId,
    { mode, dialect, pivot: request, review },
    settings,
  );
  const pivot = exportPivot(workbook, mode, request);
  return {
    workbook,
    mode,
    pivot,
    dialect,
    activeSheetId,
    manifest,
    ...settings,
    review,
  };
}

/** Facts about the proposed download. No hidden names or cell values are returned. */
export type XlsxExportReview = Readonly<{
  mode: "data-only" | "formatted";
  dialect: XlsxDialect;
  /** Name of the visible worksheet that will open. */
  openingSheet: string;
  /** Count of ordinarily hidden worksheets. */
  hidden: number;
  /** Count of worksheets excluded from ordinary Show controls. */
  veryHidden: number;
}>;

/**
 * Check the proposed workbook, opening tab, stored cell budgets and formula
 * subset in a dedicated local worker before asking the user to share data.
 * Use the same options as exportXlsx. A review builds no file and grants no
 * permission. Check the current document again before writing. Some errors,
 * including unsupported styles, pivot details and archive size limits,
 * can only surface during the actual export.
 *
 * @throws XlsxError for unsupported formulas, invalid choices, blocked or
 * interrupted jobs. Invalid timeouts throw RangeError.
 * @example
 * ```ts
 * const options = { mode: "formatted", source: "new", includeHiddenSheets: true, blocked: [], signal } as const;
 * const review = await reviewXlsxExport(snapshot, options);
 * // Abort on a change of document, revision or editing state.
 * if (await approve(review) && !signal.aborted) {
 *   const bytes = await exportXlsx(snapshot, options);
 *   if (!signal.aborted) save(bytes);
 * }
 * ```
 */
export async function reviewXlsxExport(
  workbook: Workbook,
  options: ExportOptions,
): Promise<XlsxExportReview> {
  const job = exportJob(workbook, options, true);
  const { signal, timeoutMs } = options;
  const review = await runJob<XlsxExportReview>(codecSource, job, {
    signal,
    timeoutMs,
  });
  if (signal?.aborted)
    throw new XlsxError("cancelled", "Workbook operation cancelled");
  return Object.freeze(review);
}

/**
 * Write a fresh XLSX package with literal values, supported arithmetic and local single-range SUM formulas.
 * Formatted mode includes supported numeric and visual styles, merges, approximate column widths and fresh local tables with optional product columns. A formatted export can rebuild one local PivotTable and its cache. Data-only drops styles. Both omit cached worksheet formula results. Use original bytes for an unchanged download.
 * To include hidden data in a new workbook, obtain confirmation and set
 * `source: "new"` and `includeHiddenSheets: true`. Both hidden states are
 * retained in their original positions. Hidden sheets are readable by
 * recipients. Pivot exports and files originally opened with hidden data
 * remain ineligible, even after showing all originally hidden sheets.
 * Dates stay numeric with their original epoch. Data-only removes their display formats.
 * @throws XlsxError for blocked, unsupported or cancelled jobs. Invalid timeouts throw RangeError.
 * @example
 * ```ts
 * const bytes = await exportXlsx(editor.getWorkbook(), {
 *   mode: "data-only", dialect: "strict", blocked: imported.blocked,
 *   activeSheetId: imported.activeSheetId, includeSheetDimensions: true,
 * });
 * // After the author confirms inclusion of all hidden data
 * const copy = await exportXlsx(authoredSnapshot, {
 *   mode: "formatted", source: "new", includeHiddenSheets: true, blocked: [],
 * });
 * ```
 */
export async function exportXlsx(
  workbook: Workbook,
  options: ExportOptions,
): Promise<ArrayBuffer> {
  return runJob<ArrayBuffer>(
    codecSource,
    exportJob(workbook, options, false),
    options,
  );
}
