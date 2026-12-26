import { survivingSpan, type LineDeletion } from "./delete-references.js";
import type { Layout } from "./layout.js";
import type { Formats } from "./styles.js";
import type { Workbook } from "./workbook.js";

/** Geometry lost or moved when compacting a worksheet. Counts are stored
 * ranges, independent of the number of populated cells they cover. */
export type DeletionGeometry = Readonly<{
  removedFormats: number;
  clippedFormats: number;
  shiftedFormats: number;
  removedMerges: number;
  removedWidths: number;
  shiftedLayout: number;
}>;

/** Compute final geometry before validating the corresponding cell batch.
 * A merge that shifts up may temporarily overlap existing values, so never
 * validate the shifted layout against cells from the old revision. */
export function deleteGeometry(
  book: Workbook,
  lines: LineDeletion,
  restricted: boolean,
) {
  const { axis, start, sheetId } = lines;
  const size = axis === "row" ? "rows" : "columns";
  const summary = {
    removedFormats: 0,
    clippedFormats: 0,
    shiftedFormats: 0,
    removedMerges: 0,
    removedWidths: 0,
    shiftedLayout: 0,
  };
  const formats: Formats[number][] = [];
  for (const format of book.formats ?? []) {
    const length = format[size],
      first = format[axis];
    if (
      format.sheetId !== sheetId ||
      first + length <= start ||
      length === (axis === "row" ? 1048576 : 16384)
    ) {
      formats.push(format);
      continue;
    }
    if (restricted) throw Error("Protected format range");
    const span = survivingSpan(first, first + length - 1, lines);
    if (!span) {
      summary.removedFormats++;
      continue;
    }
    const next = span[1] - span[0] + 1;
    if (next < length) summary.clippedFormats++;
    else summary.shiftedFormats++;
    // Preserve the exact order of appearance and number layers, including
    // exceptions which may become coincident after the cut.
    formats.push(Object.freeze({ ...format, [axis]: span[0], [size]: next }));
  }
  const layout: Layout[number][] = [];
  for (const item of book.layout ?? []) {
    if (item.sheetId !== sheetId || (item.kind === "width" && axis === "row")) {
      layout.push(item);
      continue;
    }
    const first = item.kind === "width" ? item.column : item[axis];
    const length = item.kind === "width" ? 1 : item[size];
    if (first + length <= start) {
      layout.push(item);
      continue;
    }
    if (restricted) throw Error("Protected layout");
    const span = survivingSpan(first, first + length - 1, lines);
    if (!span) {
      if (item.kind === "merge") summary.removedMerges++;
      else summary.removedWidths++;
      continue;
    }
    if (span[1] - span[0] + 1 !== length)
      throw Error(
        "Deletion splits a merge. Unmerge it first or delete all its lines.",
      );
    summary.shiftedLayout++;
    layout.push(Object.freeze({ ...item, [axis]: span[0] }));
  }
  return {
    formats:
      summary.removedFormats || summary.clippedFormats || summary.shiftedFormats
        ? Object.freeze(formats)
        : undefined,
    layout:
      summary.removedMerges || summary.removedWidths || summary.shiftedLayout
        ? Object.freeze(layout)
        : undefined,
    summary: Object.freeze(summary),
  };
}
