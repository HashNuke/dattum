/** Supported display codes. Unsupported workbook formats require an explicit diagnostic. */
export const numberFormats = Object.freeze([
  "General",
  "0.00",
  "#,##0.00",
  "0%",
  "0.0%",
  "0.00%",
  '"$"#,##0.00',
  "yyyy-mm-dd",
  "hh:mm:ss",
] as const);
/** A stored format code from the local numeric subset. */
export type NumberFormatCode = (typeof numberFormats)[number];
const cache = new Map<string, Intl.NumberFormat>();
export function checkCode(code: string): asserts code is NumberFormatCode {
  if (!numberFormats.includes(code as NumberFormatCode))
    throw RangeError("Unsupported number format");
}
/**
 * Display a finite number without changing its stored value. Defaults to en-US
 * and the 1900 system. Unknown codes and invalid inputs throw RangeError.
 * Negative and out-of-range dates and times display five hashes.
 * @example formatNumber(0.125, "0.0%") // "12.5%"
 */
export function formatNumber(
  value: number,
  code: string,
  {
    dateSystem = 1900,
    locale = "en-US",
  }: { dateSystem?: 1900 | 1904; locale?: string } = {},
): string {
  checkCode(code);
  if (
    typeof locale !== "string" ||
    !Number.isFinite(value) ||
    ![1900, 1904].includes(dateSystem)
  )
    throw RangeError("Invalid numeric input");
  if (code === "General") return String(value);
  if (code === "yyyy-mm-dd" || code === "hh:mm:ss") {
    const day = Math.floor(value);
    if (day < 0 || day > (dateSystem === 1900 ? 2958465 : 2957003))
      return "#####";
    if (code === "hh:mm:ss")
      return new Date((Math.round(value * 86400) % 86400) * 1000)
        .toISOString()
        .slice(11, 19);
    // Serial 60 has no Gregorian representation. Keep it out of Date.
    if (dateSystem === 1900 && day === 60) return "1900-02-29";
    if (dateSystem === 1900 && day === 0) return "1900-01-00";
    const epoch =
      dateSystem === 1904
        ? Date.UTC(1904, 0, 1)
        : Date.UTC(1899, 11, day < 60 ? 31 : 30);
    return new Date(epoch + day * 86400000).toISOString().slice(0, 10);
  }
  const key = code + "|" + locale;
  let formatter = cache.get(key);
  if (!formatter) {
    const digits = code === "0%" ? 0 : code === "0.0%" ? 1 : 2;
    formatter = new Intl.NumberFormat(locale, {
      style: code.endsWith("%")
        ? "percent"
        : code.startsWith('"')
          ? "currency"
          : "decimal",
      currency: "USD",
      minimumFractionDigits: digits,
      maximumFractionDigits: digits,
      useGrouping: code.includes(","),
    });
    if (cache.size >= 64) cache.clear();
    cache.set(key, formatter);
  }
  return formatter.format(value);
}
