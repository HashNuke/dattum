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

/** Reject a coordinate outside the finite spreadsheet grid. */
export function checkPosition({ row, column }: Cell) {
  if (
    !Number.isInteger(row) ||
    row < 0 ||
    row >= 1048576 ||
    !Number.isInteger(column) ||
    column < 0 ||
    column >= 16384
  )
    throw new RangeError("Invalid worksheet position");
}

function scalar(value: Scalar): Scalar {
  if (typeof value === "number" && Number.isFinite(value))
    return value === 0 ? 0 : value;
  if (typeof value === "boolean" || typeof value === "string") return value;
  if (value && typeof value === "object") {
    const { error } = value;
    if (typeof error === "string" && error) return Object.freeze({ error });
  }
  throw new TypeError("Invalid cell value");
}
/** Validate and freeze a stored scalar or formula without running it. */
export function copyValue(value: StoredValue): StoredValue {
  if (value && typeof value === "object" && "formula" in value) {
    // A caller can supply getters. Validate and store the very same values.
    const { formula, cached } = value;
    if (
      typeof formula !== "string" ||
      !formula.trim() ||
      formula.trimStart().startsWith("=")
    )
      throw new TypeError(
        "Expected formula source without a leading equals sign",
      );
    return Object.freeze({
      formula,
      ...(cached === undefined ? {} : { cached: scalar(cached) }),
    });
  }
  return scalar(value);
}
