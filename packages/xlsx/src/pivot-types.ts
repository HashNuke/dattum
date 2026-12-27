// Public declarations must stay independent of the worker's XML parser.
import type { PivotDefinition } from "@dattum/core";
/** Rebuild one unfiltered sum from a local named table into an empty worksheet. */
export type PivotExport = Readonly<{
  /** Source table name. */
  source: string;
  /** Destination sheet ID. */
  sheetId: string;
  /** Workbook revision associated with the report. */
  revision: number;
  /** Two text dimensions and a numeric measure. */
  definition: PivotDefinition;
}>;
/** Validated layout from a local worksheet and its matching cache. Preserve the original file for a lossless download. */
export type ImportedPivot = Readonly<{
  /** Local ID of the source worksheet. */
  sourceSheetId: string;
  /** A1 rectangle including headers. */
  range: string;
  /** Local ID of the worksheet containing the report. */
  sheetId: string;
  /** Validated fields for a fresh local calculation. */
  definition: PivotDefinition;
}>;
