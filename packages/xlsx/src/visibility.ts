import type { Workbook } from "@dattum/core";

/** A host can supply a plain object. Only the exact visible state and
 * its omitted default are safe for writers that cannot retain visibility.
 * Showing a sheet cannot authorize disclosure of previously hidden data. */
export function allVisible(book: Workbook) {
  return (
    book.sourceHiddenSheets === undefined &&
    book.sheets.every(
      ({ visibility }) => visibility === undefined || visibility === "visible",
    )
  );
}
