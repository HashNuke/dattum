import { columnName, parseAddress } from "@dattam/core";

/** Native controls collapse runs of whitespace. Keep the exact header as
 * the value and add worksheet letters when two rendered labels would match.
 * Use literal text for elements that preserve whitespace, such as an import report. */
export function columnLabels(
  headers: readonly string[],
  range: string,
  text: "native" | "literal" = "native",
) {
  const names = headers.map((name) => name.replace(/\s+/gu, " "));
  const ambiguous = new Set(names).size !== names.length;
  const first = ambiguous ? parseAddress(range.split(":")[0]).column : 0;
  return (key: string) => {
    const i = headers.indexOf(key);
    return ambiguous && i >= 0
      ? columnName(first + i) + " · " + (text === "literal" ? key : names[i])
      : key;
  };
}
