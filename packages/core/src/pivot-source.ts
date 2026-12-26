import { address } from "./index.js";
import { formatNumber, type NumberFormatCode } from "./numbers.js";
import type { PivotCell, PivotKey } from "./pivot.js";
import { numberFormats } from "./numbers.js";
import { intersects } from "./layout.js";
import type { WorksheetWindow } from "./worksheet.js";
import type { SourceRecord } from "./table-source.js";
import { tableByName } from "./tables.js";
import { readStoredCell } from "./workbook.js";
import {
  regionAddress,
  worksheetRegion,
  type worksheetData,
} from "./worksheet-data.js";

/** A full local range including one header row, or one named table on the active sheet. */
export type WorksheetPivotSource =
  | Readonly<{ range: string; table?: never }>
  | Readonly<{ table: string; range?: never }>;

/** One homogeneous field, inferred from all populated values in a source column. */
export type WorksheetPivotField = Readonly<{
  label: string;
  type: "number" | "boolean" | "text" | "blank";
}>;

type Document = ReturnType<ReturnType<typeof worksheetData>["bind"]>;

export function pivotSource(
  source: WorksheetPivotSource,
): WorksheetPivotSource {
  const { table, range } = source;
  if (typeof table === "string" && range === undefined) return { table };
  if (typeof range === "string" && table === undefined) return { range };
  throw Error("Choose one pivot source, a range or a table.");
}

// Use one byte per formatted row in affected columns only. The source is
// bounded to one million cells. Apply clipped numeric patches in sheet order,
// so earlier whole-column defaults yield to later single-cell overrides.
function sourceFormats({ state, sheet }: Document, area: WorksheetWindow) {
  const columns: Uint8Array[] = [];
  for (const patch of state.book.formats ?? []) {
    if (
      patch.sheetId !== sheet.id ||
      patch.code === undefined ||
      !intersects(area, patch)
    )
      continue;
    const code = numberFormats.indexOf(patch.code);
    const start = Math.max(patch.row - area.row, 1);
    const end = Math.min(patch.row + patch.rows - area.row, area.rows);
    const right = Math.min(
      patch.column + patch.columns,
      area.column + area.columns,
    );
    for (let x = Math.max(patch.column, area.column); x < right; x++) {
      const index = x - area.column;
      // Zero is General. Explicit General patches also clear inherited formats.
      const codes = (columns[index] ??= new Uint8Array(area.rows));
      codes.fill(code, start, end);
    }
  }
  return columns;
}

/** Read the entire rectangle in physical order. The presenter supplies the only
 * calculation. Reading a filtered projection here would lose source identities. */
export function readPivotSource(
  { state, sheet }: Document,
  source: WorksheetPivotSource,
) {
  const table =
    source.table !== undefined
      ? tableByName(state.book, source.table)
      : undefined;
  if (table && table.sheetId !== sheet.id)
    throw Error("Choose a table on the active sheet.");
  const { area, labels } = worksheetRegion(
    state,
    sheet,
    table ? regionAddress(table) : source.range!,
  );
  if (area.columns < 3)
    throw Error("Include at least three fields for a pivot table.");
  const range = regionAddress(area);
  const ids =
    table?.ids ??
    Array.from({ length: area.rows - 1 }, (_, i) => String(area.row + i + 2));
  const types: WorksheetPivotField["type"][] = [];
  const formats: NumberFormatCode[] = [];
  const codes = sourceFormats({ state, sheet }, area);
  const records: SourceRecord[] = [];
  // Table IDs are opaque. Range IDs already encode a one-based row.
  // Avoid a full scan for each contributor on the last page.
  const named = table ? new Map<string, SourceRecord>() : undefined;
  for (let i = 0; i < ids.length; i++) {
    const row = area.row + 1 + i;
    const values: PivotKey[] = [];
    for (let j = 0; j < area.columns; j++) {
      const at = { sheetId: sheet.id, row, column: area.column + j };
      const stored = readStoredCell(sheet, at);
      if (
        typeof stored === "object" &&
        "formula" in stored &&
        stored.cached !== undefined
      )
        throw Error(
          "Cached formula in " + address(at) + ". Choose an authored range.",
        );
      const value =
        typeof stored === "object" && "formula" in stored
          ? state.calculated!(at)
          : stored;
      if (typeof value === "object")
        throw Error(
          "Fix " + value.error + " in " + address(at) + " before summarizing.",
        );
      values.push(value);
      // Empty text and an absent cell group separately, but neither establishes
      // a numeric field's type or contributes to a sum or count.
      if (value === undefined || value === "") continue;
      const type =
        typeof value === "string"
          ? "text"
          : typeof value === "number"
            ? "number"
            : "boolean";
      types[j] ??= type;
      if (types[j] !== type)
        throw Error(
          "Mixed types in " +
            labels[j] +
            " at " +
            address(at) +
            ". Use one type per field.",
        );
      if (type === "number") {
        const code = numberFormats[codes[j]?.[i + 1] ?? 0];
        formats[j] ??= code;
        if (formats[j] !== code) formats[j] = "General";
      }
    }
    const record = Object.freeze({
      id: ids[i],
      row,
      values: Object.freeze(values),
    });
    named?.set(record.id, record);
    records.push(record);
  }
  const fields = Object.freeze(
    labels.map((label, i) =>
      Object.freeze({ label, type: types[i] ?? "blank" }),
    ),
  );
  const input = {
    records,
    revision: state.revision,
    table: {
      name: table?.name ?? range,
      fields: labels,
      ids,
      row: area.row,
      rows: area.rows,
      columns: area.columns,
    },
  };
  return {
    input,
    resolve(id: string) {
      return named ? named.get(id)! : records[Number(id) - area.row - 2];
    },
    fields,
    range,
    area,
    formats,
    dateSystem: state.book.dateSystem,
  };
}

export type PivotSourceData = ReturnType<typeof readPivotSource>;

export function pivotField(
  fields: readonly WorksheetPivotField[],
  field: string,
) {
  const i = fields.findIndex((f) => f.label === field);
  if (i === -1) throw Error("Unknown pivot field. Check the source headers.");
  return i;
}

// Capture the original display rules without keeping a worksheet or all
// contributing values alive when a host retains an old report.
export function reportDisplay(
  { fields, formats, dateSystem }: PivotSourceData,
  measure: number,
  count: boolean,
  locale?: string,
) {
  const code = formats[measure];
  const sumCode =
    count || !code || code === "yyyy-mm-dd" || code === "hh:mm:ss"
      ? "General"
      : code;
  return {
    label(field: string, key: PivotKey) {
      if (key === undefined) return "(blank)";
      if (key === "") return "(empty text)";
      if (typeof key === "boolean") return key ? "TRUE" : "FALSE";
      if (typeof key === "number")
        return formatNumber(
          key,
          formats[pivotField(fields, field)] ?? "General",
          { dateSystem, locale },
        );
      return key;
    },
    display(cell: PivotCell) {
      return formatNumber(cell.value, sumCode, { dateSystem, locale });
    },
  };
}
