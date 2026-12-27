import type { FormulaReference, ReferencePoint } from "./expression.js";

export type Token = { value: string; start: number; end: number };
export function bad(): never {
  throw Error("syntax");
}
export function limit(): never {
  throw RangeError("limit");
}
function endpoint(raw: string): ReferencePoint {
  const m = /^(?:(\$?)([A-Z]{1,3}))?(?:(\$?)([1-9]\d{0,6}))?$/i.exec(raw);
  if (!m || !raw) bad();
  let column = 0;
  for (const c of (m[2] ?? "").toUpperCase())
    column = column * 26 + c.charCodeAt(0) - 64;
  if (column > 16384 || Number(m[4]) > 1048576) bad();
  return Object.freeze({
    row: m[4] ? Number(m[4]) - 1 : undefined,
    column: column ? column - 1 : undefined,
    fixedColumn: !!m[1],
    fixedRow: !!m[3],
  });
}

// During typing keep complete tokens before an unfinished string or
// unknown symbol. Committed formulas always use the strict path.
export function formulaTokens(source: string, draft = false) {
  if (source.length > 8192) limit();
  // Sticky tokenization rejects gaps. Quoted cell-shaped strings never become references.
  const pattern =
    /\s+|"(?:[^"]|"")*"|'(?:[^']|'')*'|#(?:N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!)|\$?[A-Z_][A-Z_0-9.]*\$?\d*|\$\d+|(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?|<=|>=|<>|[=!():,+*/^%&<>-]/iy;
  const tokens: Token[] = [];
  while (pattern.lastIndex < source.length) {
    const match = pattern.exec(source);
    if (!match) {
      if (draft) break;
      bad();
    }
    if (match[0].trim()) {
      if (tokens.length >= 2048) limit();
      tokens.push({
        value: match[0],
        start: match.index,
        end: pattern.lastIndex,
      });
    }
  }
  return tokens;
}

export function referenceAt(tokens: Token[], at: number): FormulaReference {
  const token = tokens[at++];
  let sheet: string | undefined,
    raw = token.value;
  if (tokens[at]?.value === "!") {
    at++;
    if (!/^(?:'[^]*'|[a-z_][a-z0-9_.]*)$/i.test(raw)) bad();
    sheet = raw.startsWith("'") ? raw.slice(1, -1).replaceAll("''", "'") : raw;
    if (!sheet || /[[\]:]/.test(sheet)) bad();
    raw = (tokens[at++] ?? bad()).value;
  }
  const first = endpoint(raw);
  let last: ReferencePoint | undefined;
  if (tokens[at]?.value === ":") {
    at++;
    last = endpoint((tokens[at++] ?? bad()).value);
  }
  if (
    last
      ? (first.row === undefined) !== (last.row === undefined) ||
        (first.column === undefined) !== (last.column === undefined)
      : first.row === undefined || first.column === undefined
  )
    bad();
  return Object.freeze({
    kind: "reference" as const,
    start: token.start,
    end: tokens[at - 1].end,
    sheet,
    first,
    last,
  });
}

/** Parse one complete, unpadded A1 reference without evaluating an expression.
 * Returns undefined for malformed input, extra tokens or out-of-bounds endpoints.
 */
export function parseReference(text: string): FormulaReference | undefined {
  try {
    const tokens = formulaTokens(text);
    if (tokens.length) {
      const ref = referenceAt(tokens, 0);
      if (ref.start === 0 && ref.end === text.length) return ref;
    }
  } catch {
    // Invalid tokens are expected while a user edits an address.
  }
  return undefined;
}
