/** A raw-value filter. Text and numeric operands are never coerced. */
export type ColumnFilter = Readonly<
  { field: string } & (
    | { op: "equals"; value: string | number | boolean }
    | { op: "contains"; value: string }
    | { op: "gt" | "lt"; value: number }
    | { op: "blank" }
  )
>;
/**
 * Return the visible records in their input order, retaining the original
 * objects and IDs. Conditions combine with AND. Blank
 * treats null, undefined and empty strings as blank. The contains operator ignores case and
 * preserves whitespace. Filter the calculated values, never formula text.
 * This view projection does not restrict access to the underlying data.
 */
export function filterRecords<
  T extends { readonly values: readonly unknown[] },
>(
  records: readonly T[],
  fields: readonly string[],
  conditions: readonly ColumnFilter[],
): readonly T[] {
  if (new Set(fields).size !== fields.length)
    throw Error("Ambiguous filter fields");
  const tests = conditions.map((condition) => {
    const i = fields.indexOf(condition.field);
    if (i < 0) throw Error("Unknown filter field");
    const op = condition.op;
    if (op === "blank")
      return (r: T) =>
        r.values[i] === undefined || r.values[i] === null || r.values[i] === "";
    const { value } = condition;
    if (
      op === "equals" &&
      (typeof value === "string" ||
        typeof value === "boolean" ||
        Number.isFinite(value))
    )
      return (r: T) => r.values[i] === value;
    if (op === "contains" && typeof value === "string" && value.length) {
      const part = value.toLowerCase();
      return (r: T) => {
        const v = r.values[i];
        return typeof v === "string" && v.toLowerCase().includes(part);
      };
    }
    if (
      (op === "gt" || op === "lt") &&
      typeof value === "number" &&
      Number.isFinite(value)
    )
      return (r: T) => {
        const v = r.values[i];
        return typeof v === "number" && (op === "gt" ? v > value : v < value);
      };
    throw Error("Invalid filter condition");
  });
  return Object.freeze(records.filter((r) => tests.every((check) => check(r))));
}
