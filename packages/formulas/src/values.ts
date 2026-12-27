/** A zero-based row and column within one sheet. */
export type Cell = Readonly<{ row: number; column: number }>;
/** A stored scalar. Missing coordinates are blank, distinct from an empty string. */
export type Scalar = string | number | boolean | Readonly<{ error: string }>;
/** Formula source omits the leading equals sign. Imported caches may be stale. */
export type StoredValue =
  Scalar | Readonly<{ formula: string; cached?: Scalar }>;
/** A populated zero-based position within one sheet. */
export type StoredCell = Cell & Readonly<{ value: StoredValue }>;

/**
 * Convert a zero-based column to letters, for example 26 to AA.
 * @throws RangeError for a negative or unsafe integer.
 */
export function columnName(column: number) {
  if (!Number.isSafeInteger(column) || column < 0)
    throw new RangeError("Invalid column");
  let name = "";
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}
