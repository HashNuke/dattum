import type { Workbook } from "./workbook.js";
import type { Cell } from "./index.js";

/** Local typefaces accepted on load and during editing. No font files are loaded. */
export const fontFamilies = Object.freeze([
  "Calibri",
  "Arial",
  "Courier New",
  "Georgia",
  "Tahoma",
  "Times New Roman",
] as const);
/** Point sizes shared by the workbook, the Home controls and fresh XLSX output. */
export const fontSizes = Object.freeze([
  8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72,
] as const);

/** A complete visual style. Colors use six-digit RGB with a leading #. Border is thin on all sides. */
export type CellAppearance = Readonly<{
  /** A local family from {@link fontFamilies}. Omit it for the renderer default. */
  fontFamily?: (typeof fontFamilies)[number];
  /** A size in points from {@link fontSizes}, independent of the family. */
  fontSize?: (typeof fontSizes)[number];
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
  "fontFamily",
  "fontSize",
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
  const result: Record<string, string | boolean | number> = {};
  for (const k of keys) {
    const value = input[k];
    if (value === undefined) continue;
    if (k === "fontFamily") {
      if (!fontFamilies.some((family) => family === value))
        throw Error("Invalid font family");
    } else if (k === "fontSize") {
      if (!fontSizes.some((size) => size === value))
        throw Error("Invalid font size");
    } else if (
      k === "italic" ||
      k === "underline" ||
      k === "bold" ||
      k === "wrap"
    ) {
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
