import type { Workbook } from "./workbook.js";
import type { Cell } from "./index.js";

/** A complete visual style. Colors use six-digit RGB with a leading #. Border is thin on all sides. */
export type CellAppearance = Readonly<{
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  fill?: string;
  border?: string;
  align?: "left" | "center" | "right";
  wrap?: boolean;
}>;
const keys = [
  "bold",
  "italic",
  "underline",
  "color",
  "fill",
  "border",
  "align",
  "wrap",
] as const;
export function internAppearance(
  input: CellAppearance | null,
  pool: Map<string, CellAppearance>,
) {
  if (input === null) return null;
  if (
    !input ||
    typeof input !== "object" ||
    Array.isArray(input) ||
    Object.keys(input).some((k) => !keys.some((name) => name === k))
  )
    throw Error("Invalid cell appearance");
  const result: Record<string, string | boolean> = {};
  for (const k of keys) {
    const value = input[k];
    if (value === undefined) continue;
    if (k === "italic" || k === "underline" || k === "bold" || k === "wrap") {
      if (typeof value !== "boolean") throw Error("Invalid style flag");
    } else if (
      typeof value !== "string" ||
      (k === "align"
        ? !["left", "center", "right"].includes(value)
        : !/^#[0-9a-f]{6}$/i.test(value))
    )
      throw Error("Invalid style value");
    result[k] = value;
  }
  if (!Object.keys(result).length) throw Error("Empty appearance");
  const key = JSON.stringify(result);
  const style = pool.get(key) ?? Object.freeze(result);
  pool.set(key, style);
  return style;
}
/** Resolve the shared visual style without merging numeric codes or custom display callbacks. */
export function appearanceAt(
  book: Workbook,
  at: Cell & { sheetId: string },
): CellAppearance | undefined {
  const ranges = book.formats;
  if (!ranges) return;
  for (let i = ranges.length - 1; i >= 0; i--) {
    const r = ranges[i];
    if (
      r.appearance !== undefined &&
      r.sheetId === at.sheetId &&
      r.row <= at.row &&
      r.column <= at.column &&
      r.row + r.rows > at.row &&
      r.column + r.columns > at.column
    )
      return r.appearance ?? undefined;
  }
}
