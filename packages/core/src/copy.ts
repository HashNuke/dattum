import { intersects } from "./layout.js";
import { numericText } from "./styles.js";
import {
  address,
  columnName,
  type Cell,
  type GridPresenter,
  type WorkbookPresenter,
  type RecordPresenter,
} from "./index.js";
import { readStoredCell, type StoredValue } from "./workbook.js";
import { describe } from "./worksheet.js";
import { formatField } from "./schema.js";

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

type Value = { type: string; value?: StoredValue | null; text: string };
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
function check(value: string) {
  if (value.length > limit) throw RangeError("Copy up to 1 MiB");
  return value;
}
function escapeHtml(text: string) {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}
function encode(cell: Value, settings: Required<CopyOptions>, header = false) {
  const { type, value } = cell;
  const raw = settings.representation === "raw";
  let text = check(
    !raw
      ? cell.text
      : value == null
        ? ""
        : typeof value === "object"
          ? "error" in value
            ? value.error
            : ""
          : type === "formula"
            ? "=" + value
            : String(value),
  );
  if (settings.format === "json")
    return JSON.stringify(raw ? { type, value } : text);
  if (
    settings.safe &&
    /^[\s\uFEFF]*[=+@-]|^[\t\r\n]/u.test(text) &&
    !(typeof value === "number" && String(value) === text)
  )
    text = "'" + text;
  if (settings.format === "html") {
    const tag = header ? "th" : "td";
    return "<" + tag + ">" + escapeHtml(text) + "</" + tag + ">";
  }
  const delimiter = settings.format === "csv" ? "," : "\t";
  return text.includes(delimiter) || /["\r\n]/.test(text)
    ? '"' + text.replaceAll('"', '""') + '"'
    : text;
}

/**
 * Serialize the current selection in visible order. Defaults to displayed TSV
 * without headers. Raw JSON preserves scalar types and distinguishes blanks
 * from null. Formula caches are unverified. No clipboard access is performed.
 * @throws Error on an empty, denied or stale selection, more than 10,000 cells,
 * or over 1 MiB of UTF-8 output.
 */
export function copySelection(view: CopyView, options: CopyOptions = {}) {
  const settings = Object.freeze({
    format: options.format ?? "tsv",
    representation: options.representation ?? "display",
    headers: options.headers ?? false,
    formulas: options.formulas ?? false,
    safe: options.safe ?? true,
  });
  if (
    !["tsv", "csv", "html", "json"].includes(settings.format) ||
    !["raw", "display"].includes(settings.representation) ||
    [settings.safe, settings.formulas, settings.headers].some(
      (v) => typeof v !== "boolean",
    )
  )
    throw Error("Invalid copy settings");
  const snapshot = view.getSnapshot();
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
  const legacy = "data" in snapshot ? snapshot.data : undefined;
  const records =
    "state" in snapshot
      ? snapshot.state
      : legacy?.kind === "table"
        ? legacy
        : undefined;
  const sheet =
    "book" in snapshot
      ? snapshot.book.sheets.find((s) => s.id === snapshot.sheetId)
      : undefined;
  const rules = [...(policies.get(view) ?? [])];
  const left = Math.min(band.anchor.column, band.extent.column);
  const width = Math.abs(band.anchor.column - band.extent.column) + 1;
  const columns = Array.from({ length: width }, (_, i) => left + i);
  const rows = Array.from(band.rows());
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
  function read(row: number, column: number): Value {
    const result = stored(row, column);
    if (settings.representation === "raw" || result.type === "formula")
      return result;
    if ("display" in snapshot && "data" in snapshot)
      return { ...result, text: snapshot.display.read({ row, column }) };
    if ("state" in snapshot)
      return {
        ...result,
        text: snapshot.format(
          {
            id: snapshot.state.rows[row].id,
            field: snapshot.state.columns[column].field,
          },
          result.value,
          result.text,
        ),
      };
    if ("book" in snapshot && sheet) {
      const at = { sheetId: sheet.id, row, column };
      const stale =
        snapshot.book.revision > 0 &&
        result.type === "unverified-cache" &&
        typeof result.value === "number";
      const raw = stale ? undefined : result.value;
      const fallback = stale
        ? "Stale"
        : numericText(
            snapshot.book,
            at,
            raw,
            result.text,
            snapshot.format.locale,
          );
      return { ...result, text: snapshot.format(at, raw, fallback) };
    }
    return result;
  }
  function stored(row: number, column: number): Value {
    if (sheet && "book" in snapshot) {
      const value = readStoredCell(sheet, { row, column });
      if (
        !settings.formulas &&
        snapshot.calculated &&
        typeof value === "object" &&
        "formula" in value
      )
        return worksheetValue(
          snapshot.calculated({ sheetId: sheet.id, row, column }),
          false,
        );
      return worksheetValue(value, settings.formulas);
    }
    if ("state" in snapshot) {
      const c = snapshot.state.columns[column];
      const value = snapshot.state.rows[row][c.field];
      return {
        type: value === null ? "null" : c.type,
        value,
        text: formatField(c, value),
      };
    }
    const value =
      legacy?.kind === "spreadsheet"
        ? legacy.cells[address({ row, column })]
        : records?.rows[row][records.columns[column].field];
    return {
      type: value === undefined ? "blank" : "text",
      value,
      text: String(value ?? ""),
    };
  }
  const { format } = settings;
  const parts: string[] = [];
  let length = 0;
  function append(text: string) {
    length += text.length;
    if (length > limit) throw RangeError("Copy up to 1 MiB");
    parts.push(text);
  }
  if (format === "html") append("<table>");
  if (format === "json")
    append('{"version":1,"representation":"' + settings.representation + '",');
  function line(row: number | undefined) {
    const header = row === undefined;
    if (format === "html") append("<tr>");
    if (format === "json") append("[");
    columns.forEach((column, i) => {
      if (i && format !== "html") append(format === "tsv" ? "\t" : ",");
      const title = records?.columns[column].title ?? columnName(column);
      append(
        encode(
          row === undefined
            ? { type: "text", text: title, value: title }
            : read(row, column),
          settings,
          header,
        ),
      );
    });
    if (format === "html") append("</tr>");
    if (format === "json") append("]");
  }
  if (settings.headers) {
    if (format === "json") append('"headers":');
    line(undefined);
    if (format === "json") append(",");
    else if (format !== "html") append("\r\n");
  }
  if (format === "json") append('"rows":[');
  rows.forEach((row, i) => {
    if (i && format !== "html") append(format === "json" ? "," : "\r\n");
    line(row);
  });
  if (format === "json") append("]}");
  if (format === "html") append("</table>");
  const text = parts.join("");
  if (new TextEncoder().encode(text).length > limit)
    throw RangeError("Copy up to 1 MiB");
  if (snapshot !== view.getSnapshot()) throw Error("Selection changed");
  return { text, format, rows: rows.length, columns: width };
}
