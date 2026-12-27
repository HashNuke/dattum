import { parseAddress } from "@dattum/core";

// Validate the anchor positions before removing them. The core address parser
// enforces both worksheet boundaries, including the last column XFD.
function endpoint(token: string) {
  if (!/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/.test(token)) return false;
  try {
    parseAddress(token.replaceAll("$", ""));
    return true;
  } catch {
    return false;
  }
}

/** Conservative interchange subset shared by import diagnostics and export.
 * A local SUM may contain exactly one finite rectangle, in either direction.
 * Match the complete source so extra arguments, qualifiers and nested calls
 * cannot widen the set of formulas copied into a new spreadsheet. */
export function safeFormula(source: string) {
  if (source.length > 8192) return false;
  const sum = /^SUM\(([A-Z0-9$]+):([A-Z0-9$]+)\)$/i.exec(source);
  if (sum)
    return endpoint(sum[1].toUpperCase()) && endpoint(sum[2].toUpperCase());
  return source
    .split(/[+*/-]/)
    .every((token) => /^\d+(?:\.\d+)?$/.test(token) || endpoint(token));
}
