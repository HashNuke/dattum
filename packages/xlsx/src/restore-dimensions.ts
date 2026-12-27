import { readStoredCell, type Workbook } from "@dattum/core";
import {
  bounds,
  contains,
  describe,
  type XlsxDimensionDeclaration,
  type XlsxSheetDimension,
} from "./dimensions.js";
import { XlsxError } from "./job.js";

function invalid(): never {
  throw new XlsxError("invalid", "Invalid worksheet range report.");
}

function rectangle(ref: string) {
  const area = bounds(ref);
  if (!area || describe(area) !== ref) invalid();
  return area;
}

function declaration(
  value: XlsxDimensionDeclaration,
): XlsxDimensionDeclaration {
  if (!value) invalid();
  const { status } = value;
  if (status === "absent") return Object.freeze({ status });
  if (status === "valid") return Object.freeze({ status, ref: value.ref });
  if (status === "invalid") {
    const { reason } = value;
    if (
      reason === "duplicate" ||
      reason === "malformed" ||
      reason === "misplaced"
    )
      return Object.freeze({ status, reason });
  }
  invalid();
}

/** The native worker observed the actual XML, including blank cells that are
 * absent from core. Verify the transferred bounds and the proposed jump in
 * constant space per sheet, then own only the documented fields. */
export function restoreDimensions(
  reports: readonly XlsxSheetDimension[],
  workbook: Workbook,
) {
  if (!Array.isArray(reports) || reports.length !== workbook.sheets.length)
    invalid();
  return Object.freeze(
    workbook.sheets.map((sheet, i): XlsxSheetDimension => {
      const report: XlsxSheetDimension = reports[i];
      if (report?.sheetId !== sheet.id) invalid();
      const saved = declaration(report.declaration);
      const { cellRecords, outside } = report;
      const records = cellRecords === null ? undefined : rectangle(cellRecords);
      const declared =
        saved.status === "valid" ? rectangle(saved.ref) : undefined;
      // The maxima can come from different populated cells. Any rectangle
      // enclosing them must also contain this corner, even if it is blank.
      const last = sheet.rows
        ? { row: sheet.rows - 1, column: sheet.columns - 1 }
        : undefined;
      if (last && (!records || !contains(records, last))) invalid();
      const entry = { sheetId: sheet.id, declaration: saved, cellRecords };
      if (
        !records ||
        !declared ||
        (contains(declared, records.start) && contains(declared, records.end))
      ) {
        if (outside !== undefined) invalid();
        return Object.freeze(entry);
      }
      if (!outside) invalid();
      const { address, kind } = outside;
      const at = rectangle(address);
      if (
        (kind === "blank" && last && !contains(declared, last)) ||
        address.includes(":") ||
        !contains(records, at.start) ||
        contains(declared, at.start) ||
        kind !==
          (readStoredCell(sheet, at.start) === undefined ? "blank" : "content")
      )
        invalid();
      return Object.freeze({
        ...entry,
        outside: Object.freeze({ address, kind }),
      });
    }),
  );
}
