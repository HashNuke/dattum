import { parseAddress } from "@dattam/core";

/** Conservative interchange subset until the full dialect parser is available. */
export function safeFormula(source: string) {
  if (source.length > 8192) return false;
  const tokens = source.split(/[+*/-]/);
  return tokens.every((token) => {
    if (/^\d+(?:\.\d+)?$/.test(token)) return true;
    if (!/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/.test(token)) return false;
    try {
      parseAddress(token.replaceAll("$", ""));
      return true;
    } catch {
      return false;
    }
  });
}
