import { intersects } from "./layout.js";
import { numericText } from "./styles.js";
import {
  type Cell,
  type GridPresenter,
  type WorkbookPresenter,
  type RecordPresenter,
} from "./index.js";
import { readStoredCell, type StoredValue } from "./workbook.js";
import { describe } from "./worksheet.js";

/** A host-owned view with a local selection. */
export type CopyView = GridPresenter | WorkbookPresenter | RecordPresenter;
/** Select displayed text or canonical values. Formula source requires explicit permission. */
export type CopyOptions = Readonly<{
  format?: "tsv" | "csv" | "html" | "json";
  representation?: "display" | "raw";
  headers?: boolean;
  formulas?: boolean;
  /** Prefix formula-like strings in delimited and HTML output. Defaults to true. */
  safe?: boolean;
}>;
/** View coordinates and stable identity supplied to host copy policies before serialization. */
export type CopyTarget = Readonly<
  Cell &
    Required<CopyOptions> & { sheetId?: string; id?: string; field?: string }
>;
type Policy = (target: CopyTarget) => boolean;
const policies = new WeakMap<CopyView, Set<Policy>>();
/**
 * Restrict copying in a view. Every policy must return true for every selected
 * cell. Formula source requires at least one policy. Hosts must check the
 * formulas flag explicitly when granting only display access.
 * @returns Idempotent removal of this registration.
 */
export function registerCopyPolicy(view: CopyView, policy: Policy) {
  const list = policies.get(view) ?? new Set<Policy>();
  const entry: Policy = (t) => policy(t);
  list.add(entry);
  policies.set(view, list);
  return () => {
    list.delete(entry);
  };
}

export type Value = { type: string; value?: StoredValue | null; text: string };
function worksheetValue(
  value: StoredValue | undefined,
  source: boolean,
): Value {
  if (typeof value === "object" && "formula" in value) {
    if (source)
      return {
        type: "formula",
        value: value.formula,
        text: "=" + value.formula,
      };
    // Missing caches must never fall back to source text without authorization.
    return {
      type: "unverified-cache",
      value: value.cached,
      text: value.cached === undefined ? "" : describe(value.cached).text,
    };
  }
  const { kind, text } = describe(value);
  return { type: kind, value, text };
}
const limit = 1024 * 1024;
export function check(value: string) {
  if (value.length > limit) throw RangeError("Copy up to 1 MiB");
  return value;
}
export function safeText(text: string, value: Value["value"]) {
  if (
    /^[\s\uFEFF]*[=+@-]|^[\t\r\n]/u.test(text) &&
    !(typeof value === "number" && String(value) === text)
  )
    text = "'" + text;
  return text;
}
export function delimit(text: string, format: "csv" | "tsv") {
  const delimiter = format === "csv" ? "," : "\t";
  return text.includes(delimiter) || /["\r\n]/.test(text)
    ? '"' + text.replaceAll('"', '""') + '"'
    : text;
}

type Area = {
  snapshot: ReturnType<CopyView["getSnapshot"]>;
  sheet?: WorkbookState["book"]["sheets"][number];
  rows: number[];
  columns: number[];
};
type RecordKeys = {
  rows: readonly { id: string }[];
  columns: readonly { field: string }[];
};
// Authorize the complete rectangle before any formatter or value reader runs.
// Keep target shapes and ordering identical for native and custom copy.
function authorize(
  view: CopyView,
  settings: Required<CopyOptions>,
  { snapshot, sheet, rows, columns }: Area,
  records?: RecordKeys,
) {
  const rules = [...(policies.get(view) ?? [])];
  for (const row of rows)
    for (const column of columns) {
      const target = Object.freeze({
        ...settings,
        row,
        column,
        sheetId: sheet?.id,
        id: records?.rows[row].id,
        field: records?.columns[column].field,
      });
      if (
        (settings.formulas && !rules.length) ||
        rules.some((allow) => allow(target) !== true)
      )
        throw Error("Copy not permitted");
    }
  if (view.getSnapshot() !== snapshot) throw Error("Selection changed");
}

// The selected list can contain disjoint physical rows in display order.
// Authorize them all before invoking even one custom display formatter.
export function copySheetRows(
  view: WorkbookPresenter,
  snapshot: WorkbookState,
  sheet: WorkbookState["book"]["sheets"][number],
  ids: readonly string[],
  left: number,
  right: number,
  settings: Required<CopyOptions>,
) {
  if (ids.length * (right - left + 1) > 10000)
    throw RangeError("Copy at most 10,000 cells");
  const rows = ids.map((id) => Number(id) - 1);
  const columns = Array.from({ length: right - left + 1 }, (_, i) => left + i);
  return worksheetOutput(
    view,
    { snapshot, sheet, rows, columns },
    settings,
    "tsv",
  ).text;
}

function positions(snapshot: Area["snapshot"]) {
  const { band } = snapshot;
  if (
    "book" in snapshot &&
    snapshot.book.layout?.some(
      (m) =>
        m.kind === "merge" &&
        m.sheetId === snapshot.sheetId &&
        intersects(m, snapshot.range),
    )
  )
    throw Error("Cannot copy merged cells");
  if (!band.count) throw Error("Empty selection");
  if (band.count > 10000) throw RangeError("Copy at most 10,000 cells");
  const sheet =
    "book" in snapshot
      ? snapshot.book.sheets.find((s) => s.id === snapshot.sheetId)
      : undefined;
  const left = Math.min(band.anchor.column, band.extent.column);
  const width = Math.abs(band.anchor.column - band.extent.column) + 1;
  const columns = Array.from({ length: width }, (_, i) => left + i);
  const rows = Array.from(band.rows());
  return { snapshot, sheet, columns, rows };
}

// Record grids supply their stable IDs here. Worksheet-only hosts can omit
// both record schemas and the rich export encoders from their bundle.
export function selection(view: CopyView, settings: Required<CopyOptions>) {
  const area = positions(view.getSnapshot());
  const { snapshot } = area;
  const legacy = "data" in snapshot ? snapshot.data : undefined;
  const records =
    "state" in snapshot
      ? snapshot.state
      : legacy?.kind === "table"
        ? legacy
        : undefined;
  authorize(view, settings, area, records);
  return { ...area, legacy, records };
}
type WorkbookState = ReturnType<WorkbookPresenter["getSnapshot"]>;
export function workbookValue(
  snapshot: WorkbookState,
  sheet: WorkbookState["book"]["sheets"][number],
  row: number,
  column: number,
  settings: Required<CopyOptions>,
): Value {
  const value = readStoredCell(sheet, { row, column });
  const at = { sheetId: sheet.id, row, column };
  const result =
    !settings.formulas &&
    snapshot.calculated &&
    typeof value === "object" &&
    "formula" in value
      ? worksheetValue(snapshot.calculated(at), false)
      : worksheetValue(value, settings.formulas);
  if (settings.representation === "raw" || result.type === "formula")
    return result;
  const stale =
    snapshot.book.revision > 0 &&
    result.type === "unverified-cache" &&
    typeof result.value === "number";
  const raw = stale ? undefined : result.value;
  const fallback = stale
    ? "Stale"
    : numericText(snapshot.book, at, raw, result.text, snapshot.format.locale);
  return { ...result, text: snapshot.format(at, raw, fallback) };
}

export function output(view: CopyView, area: Area) {
  const parts: string[] = [];
  let length = 0;
  function append(text: string) {
    length += text.length;
    if (length > limit) throw RangeError("Copy up to 1 MiB");
    parts.push(text);
  }
  function finish<F extends Required<CopyOptions>["format"]>(format: F) {
    const text = parts.join("");
    if (new TextEncoder().encode(text).length > limit)
      throw RangeError("Copy up to 1 MiB");
    if (area.snapshot !== view.getSnapshot()) throw Error("Selection changed");
    return {
      text,
      format,
      rows: area.rows.length,
      columns: area.columns.length,
    };
  }
  return { append, finish };
}

/**
 * Copy a workbook selection as displayed TSV (default) or CSV for a keyboard
 * shortcut or menu. Omits headers and formula source. Applies host policies,
 * number formats, custom display formatters and formula-like text escaping.
 * Use copySelection for additional formats and raw values.
 * @throws Error on an invalid format, merged, stale or denied selection,
 * more than 10,000 cells or over 1 MiB of UTF-8 output.
 * @example
 * ```ts
 * const {text} = copyWorksheetText(presenter, "csv");
 * ```
 */
export function copyWorksheetText(
  view: WorkbookPresenter,
  format: "tsv" | "csv" = "tsv",
) {
  if (format !== "tsv" && format !== "csv")
    throw Error("Invalid copy settings");
  const settings = Object.freeze({
    format,
    representation: "display",
    headers: false,
    formulas: false,
    safe: true,
  } as const);
  return worksheetOutput(view, positions(view.getSnapshot()), settings, format);
}

function worksheetOutput<F extends "tsv" | "csv">(
  view: WorkbookPresenter,
  area: Area,
  settings: Required<CopyOptions>,
  format: F,
) {
  const { snapshot, sheet, columns, rows } = area;
  if (!("book" in snapshot) || !sheet)
    throw Error("Expected workbook selection");
  authorize(view, settings, area);
  const { append, finish } = output(view, area);
  for (const [i, row] of rows.entries()) {
    if (i) append("\r\n");
    for (const [j, column] of columns.entries()) {
      if (j) append(format === "csv" ? "," : "\t");
      const cell = workbookValue(snapshot, sheet, row, column, settings);
      append(delimit(safeText(check(cell.text), cell.value), format));
    }
  }
  return finish(format);
}
