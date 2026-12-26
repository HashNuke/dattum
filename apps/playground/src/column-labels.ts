import { columnName, parseAddress } from "@dattam/core";

/** Native controls collapse runs of whitespace. Keep the exact header as
 * the value and add worksheet letters when two rendered labels would match. */
export function columnLabels(headers: readonly string[], range: string) {
  const names = headers.map((name) => name.replace(/\s+/gu, " "));
  const ambiguous = new Set(names).size !== names.length;
  const first = ambiguous ? parseAddress(range.split(":")[0]).column : 0;
  return (key: string) => {
    const i = headers.indexOf(key);
    return ambiguous && i >= 0 ? columnName(first + i) + " · " + names[i] : key;
  };
}
