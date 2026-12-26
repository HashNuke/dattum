/** A canonical scalar in a strict record. Dates and option IDs are stored as strings. */
export type FieldValue = string | number | boolean | null;
/** A single-select ID is stable across changes to its visible label. */
export type SelectOption = Readonly<{ id: string; label: string }>;
/** A strict column declaration. All fields are required unless nullable is true. */
export type StrictColumn = Readonly<
  { field: string; title: string; nullable?: boolean } & (
    | { type: "number"; integer?: boolean; min?: number; max?: number }
    | { type: "singleSelect"; options: readonly SelectOption[] }
    | { type: "text" }
    | { type: "boolean" }
    | { type: "date" }
  )
>;
/** Derive a stored scalar from a literal column, including option ID and null constraints. */
export type ColumnValue<C extends StrictColumn> = C extends StrictColumn
  ? | (C extends { type: "number" }
        ? number
        : C extends { type: "boolean" }
          ? boolean
          : C extends { type: "singleSelect" }
            ? C["options"][number]["id"]
            : string)
    | ("nullable" extends keyof C
        ? true extends C["nullable"]
          ? null
          : never
        : never)
  : never;
/** A row identified independently of its current sorted position. */
export type StrictRecord<
  C extends readonly StrictColumn[] = readonly StrictColumn[],
> = Readonly<
  { id: string } & (string extends C[number]["field"]
    ? Record<string, FieldValue>
    : { [K in C[number] as K["field"]]: ColumnValue<K> })
>;
/** Validation failure. Indices are zero-based, and no rejected cell value is included. */
export type FieldIssue = Readonly<{
  code: string;
  field: string;
  expected: string;
  id?: string;
  sourceRow?: number;
  operationIndex?: number;
}>;
/** An atomic operation that did not publish. */
export type FieldFailure = Readonly<{ ok: false; error: FieldIssue }>;
export function failure(
  code: string,
  field: string,
  expected: string,
  location: Partial<FieldIssue> = {},
): FieldFailure {
  return { ok: false, error: { code, field, expected, ...location } };
}
function isObject(v: unknown): v is Record<string, unknown> {
  return !!v && typeof v === "object" && !Array.isArray(v);
}
function name(v: unknown): v is string {
  return typeof v === "string" && !!v.trim();
}
function optional(v: unknown) {
  return v === undefined || typeof v === "boolean";
}
function column(input: unknown): StrictColumn | undefined {
  if (
    !isObject(input) ||
    !name(input.field) ||
    input.field === "id" ||
    !name(input.title) ||
    !optional(input.nullable)
  )
    return;
  const { field, title, type } = input;
  const base = { field, title, nullable: input.nullable === true };
  const fields = ["type", "field", "title", "nullable"];
  if (type === "number") fields.push("min", "max", "integer");
  if (type === "singleSelect") fields.push("options");
  if (Object.keys(input).some((k) => !fields.includes(k))) return;
  if (type === "text" || type === "boolean" || type === "date")
    return Object.freeze({ ...base, type });
  if (type === "number") {
    const { min, max, integer } = input;
    if (
      !optional(integer) ||
      (min !== undefined && typeof min !== "number") ||
      (max !== undefined && typeof max !== "number")
    )
      return;
    if (
      (min !== undefined && !Number.isFinite(min)) ||
      (max !== undefined && !Number.isFinite(max)) ||
      (min !== undefined &&
        max !== undefined &&
        (min > max || (integer && Math.ceil(min) > Math.floor(max))))
    )
      return;
    return Object.freeze({
      ...base,
      type,
      min,
      max,
      integer: integer === true,
    });
  }
  if (
    type === "singleSelect" &&
    Array.isArray(input.options) &&
    input.options.length
  ) {
    const ids = new Set<string>(),
      options: SelectOption[] = [];
    for (const option of input.options) {
      if (
        !isObject(option) ||
        !name(option.id) ||
        !name(option.label) ||
        ids.has(option.id)
      )
        return;
      ids.add(option.id);
      options.push(Object.freeze({ id: option.id, label: option.label }));
    }
    return Object.freeze({ ...base, type, options: Object.freeze(options) });
  }
}
function calendar(s: string) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const [y, m, d] = s.split("-").map(Number);
  const leap = y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0);
  return (
    y >= 1 &&
    m >= 1 &&
    m <= 12 &&
    d >= 1 &&
    d <= [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]
  );
}
/** Internal canonical check shared by initialization and incremental edits. */
export function issue(c: StrictColumn, v: unknown) {
  if (v === null) return c.nullable ? undefined : "required";
  switch (c.type) {
    case "number":
      return typeof v !== "number" || !Number.isFinite(v)
        ? "type"
        : c.integer && !Number.isInteger(v)
          ? "integer"
          : v < (c.min ?? -Infinity) || v > (c.max ?? Infinity)
            ? "range"
            : undefined;
    case "date":
      return typeof v === "string" && calendar(v) ? undefined : "date";
    case "singleSelect":
      return c.options.some((o) => o.id === v) ? undefined : "option";
    default:
      return typeof v === (c.type === "text" ? "string" : "boolean")
        ? undefined
        : "type";
  }
}
/** Parse explicit user text. Empty text remains text. Use null for a separate clear operation.
 * @throws Error if the value is invalid or an option is ambiguous.
 */
export function parseField(c: StrictColumn, text: string): FieldValue {
  if (typeof text !== "string") throw Error("Expected text");
  let value: FieldValue = text;
  if (
    c.type === "number" &&
    /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text)
  ) {
    value = Number(text) || 0;
    if (value === 0 && /[1-9]/.test(text.split(/[Ee]/)[0]))
      throw Error("Decimal underflow");
  }
  if (c.type === "boolean" && /^(true|false)$/i.test(text))
    value = text.toLowerCase() === "true";
  if (c.type === "singleSelect") {
    const matches = c.options.filter((o) => o.id === text || o.label === text);
    if (matches.length > 1) throw Error("Ambiguous option");
    if (matches.length) value = matches[0].id;
  }
  const code = issue(c, value);
  if (code) throw Error("Invalid " + c.type + " (" + code + ")");
  return value;
}
/** Display an option label or scalar without modifying the record. Null renders empty. */
export function formatField(c: StrictColumn, v: FieldValue) {
  if (v === null) return "";
  if (c.type === "singleSelect")
    return c.options.find((o) => o.id === v)?.label ?? "";
  return String(v);
}
/** Validate all input before returning owned immutable rows and columns. Omitted nullable values become null. */
export function validateRecords(
  input: unknown,
  records: unknown,
):
  | FieldFailure
  | Readonly<{
      ok: true;
      columns: readonly StrictColumn[];
      rows: readonly StrictRecord[];
    }> {
  if (!Array.isArray(input) || !input.length)
    return failure("schema", "columns", "nonempty columns");
  const columns: StrictColumn[] = [],
    fields = new Set<string>();
  for (const raw of input) {
    const c = column(raw);
    if (!c || fields.has(c.field))
      return failure(
        "schema",
        isObject(raw) && name(raw.field) ? raw.field : "columns",
        "unique valid column",
      );
    columns.push(c);
    fields.add(c.field);
  }
  if (!Array.isArray(records)) return failure("records", "rows", "array");
  const ids = new Set<string>(),
    rows: StrictRecord[] = [];
  for (let sourceRow = 0; sourceRow < records.length; sourceRow++) {
    const raw: unknown = records[sourceRow];
    if (!isObject(raw) || !Object.hasOwn(raw, "id") || !name(raw.id))
      return failure("invalidId", "id", "nonempty string", { sourceRow });
    const id = raw.id;
    if (ids.has(id))
      return failure("duplicateId", "id", "unique string", { sourceRow, id });
    ids.add(id);
    for (const key of Object.keys(raw))
      if (key !== "id" && !fields.has(key))
        return failure("unknownField", key, "declared field", {
          sourceRow,
          id,
        });
    const row: Record<string, FieldValue> = Object.create(null);
    row.id = id;
    for (const c of columns) {
      const has = Object.hasOwn(raw, c.field);
      const value = has ? raw[c.field] : null;
      const code = !has && !c.nullable ? "missing" : issue(c, value);
      if (code) return failure(code, c.field, c.type, { id, sourceRow });
      row[c.field] = value === 0 ? 0 : (value as FieldValue);
    }
    rows.push(Object.freeze(row) as StrictRecord);
  }
  return Object.freeze({
    ok: true,
    columns: Object.freeze(columns),
    rows: Object.freeze(rows),
  });
}
