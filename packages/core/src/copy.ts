import { address, columnName } from "./index.js";
import { formatField } from "./schema.js";
import {
  selection,
  workbookValue,
  output,
  safeText,
  delimit,
  check,
  type Value,
  type CopyView,
  type CopyOptions,
} from "./copy-workbook.js";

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
  if (settings.safe) text = safeText(text, value);
  if (settings.format === "html") {
    const tag = header ? "th" : "td";
    return "<" + tag + ">" + escapeHtml(text) + "</" + tag + ">";
  }
  return delimit(text, settings.format);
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
  const area = selection(view, settings);
  const { snapshot, legacy, records, sheet, rows, columns } = area;
  function read(row: number, column: number): Value {
    if ("book" in snapshot) {
      if (!sheet) throw Error("Expected workbook selection");
      return workbookValue(snapshot, sheet, row, column, settings);
    }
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
    return result;
  }
  function stored(row: number, column: number): Value {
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
  const { append, finish } = output(view, area);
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
  return finish(format);
}
