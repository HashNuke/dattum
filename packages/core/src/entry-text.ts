import type { CellWrite } from "./transactions.js";

type Value = CellWrite["value"];
// Keep the decimal grammar independent of display locale. The disjoint forms
// protect identifiers such as 007 and avoid treating dates as arithmetic.
const decimal = /^[+-]?((?:0|[1-9]\d*)(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/** Parse free-form worksheet text. Paste uses only this scalar grammar. */
export function parseEntryText(text: string, previous?: Value): Value {
  if (typeof text !== "string") throw Error("Expected text");
  if (text === "") return undefined;
  if (text.startsWith("'")) return text.slice(1);
  // A number supplied by a host may need 17 digits to round-trip. F2 then
  // Enter must never silently turn that unchanged number into an identifier.
  if (typeof previous === "number" && String(previous) === text)
    return previous;
  if (/^(?:true|false)$/i.test(text)) return text.length === 4;
  const match = decimal.exec(text);
  if (!match) return text;
  const digits = match[1].replace(".", "").replace(/^0+/, "");
  if (digits.length > 15) return text;
  const value = Number(text);
  // Subnormal magnitudes may lose even a single significant digit.
  if (
    !Number.isFinite(value) ||
    (digits.length && Math.abs(value) < 2 ** -1022)
  )
    return text;
  return value || 0;
}

/** Show raw values. Preserve text that resembles a number, Boolean or formula. */
export function entryText(value: Value): string {
  if (value === undefined) return "";
  if (typeof value === "string")
    return value.startsWith("=") ||
      (value.endsWith("%") &&
        typeof parseEntryText(value.slice(0, -1)) === "number") ||
      parseEntryText(value) !== value
      ? "'" + value
      : value;
  return typeof value === "boolean"
    ? value
      ? "TRUE"
      : "FALSE"
    : String(value);
}
