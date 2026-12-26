import {
  issue,
  parseField,
  validateRecords,
  type StrictRecord,
  type StrictColumn,
  type FieldIssue,
  type FieldValue,
} from "./schema.js";
import { records, type StrictGrid, type StrictConfig } from "./strict-grid.js";
import { readStoredCell } from "./workbook.js";
import type { WorkbookEditor } from "./transactions.js";

/** Bounded conversion diagnostics. Source coordinates are zero-based. */
export type ConversionError = FieldIssue & Readonly<{ sourceColumn?: number }>;
/** A local single-use review. Keep raw samples private to authorized reviewers. */
export type Conversion<T, S> = Readonly<{ count: number }> &
  (
    | Readonly<{
        ok: false;
        rejected: number;
        errors: readonly ConversionError[];
      }>
    | Readonly<{
        ok: true;
        sample: readonly S[];
        /** Consume the review. Throws if the source changed or the review expired. */
        commit: () => T;
        /** Release this review without changing the source. Safe to repeat. */
        cancel: () => void;
      }>
  );
/** A representative before and after pair, tied to a stable record ID. */
export type ConversionSample = Readonly<{
  id: string;
  before: FieldValue;
  after: FieldValue;
}>;
/** A dynamic session exposes broad scalar types because a confirmed migration can change a field's type. */
export interface SchemaSession extends StrictGrid {
  /** Propose a replacement for an existing field. Explicit mappings use old and new option IDs.
   * Commit returns a revision and throws on stale, cancelled or consumed reviews.
   */
  previewColumn(
    column: StrictColumn,
    remap?: Readonly<Record<string, string>>,
  ): Conversion<number, ConversionSample>;
}
function review<T, S>(
  count: number,
  sample: S[],
  apply: () => T,
): Conversion<T, S> {
  let action: (() => T) | undefined = apply;
  return Object.freeze({
    ok: true,
    count,
    sample: Object.freeze(sample),
    cancel() {
      action = undefined;
    },
    commit() {
      const use = action;
      action = undefined;
      if (!use) throw Error("Conversion cancelled or consumed");
      return use();
    },
  });
}
function rejected(
  count: number,
  errors: ConversionError[],
  total = errors.length,
) {
  return {
    ok: false as const,
    count,
    rejected: total,
    errors: errors.slice(0, 10),
  };
}
/** Open an editable schema session. Use createDataGrid for fixed column inference instead. */
export function createSchemaSession(config: StrictConfig): SchemaSession {
  const session = records(config);
  return {
    ...session.grid,
    previewColumn(column, remap = {}) {
      const base = session.grid.getState(),
        { columns, rows } = session.source();
      const count = rows.length;
      if (!column || typeof column.field !== "string")
        return rejected(count, [
          { code: "schema", field: "column", expected: "valid field" },
        ]);
      const previous = columns.find((c) => c.field === column.field);
      if (!previous)
        return rejected(count, [
          {
            code: "unknownField",
            field: column.field,
            expected: "known field",
          },
        ]);
      const checked = validateRecords(
        columns.map((c) => (c === previous ? column : c)),
        [],
      );
      if (!checked.ok) return rejected(count, [checked.error]);
      const c = checked.columns.find((c) => c.field === column.field)!;
      if (
        !remap ||
        typeof remap !== "object" ||
        Array.isArray(remap) ||
        Object.entries(remap).some(
          ([old, id]) =>
            previous.type !== "singleSelect" ||
            c.type !== "singleSelect" ||
            !previous.options.some((o) => o.id === old) ||
            !c.options.some((o) => o.id === id),
        )
      )
        return rejected(count, [
          {
            field: c.field,
            code: "remap",
            expected: "existing and replacement option IDs",
          },
        ]);
      const errors: ConversionError[] = [],
        sample: ConversionSample[] = [],
        next: StrictRecord[] = [];
      let invalid = 0;
      for (const [sourceRow, row] of rows.entries()) {
        const before = row[c.field];
        let after = before;
        try {
          if (
            typeof before === "string" &&
            previous.type === "text" &&
            c.type !== "text"
          )
            after = parseField(c, before);
          else if (
            previous.type === "singleSelect" &&
            c.type === "singleSelect" &&
            typeof before === "string" &&
            Object.hasOwn(remap, before)
          )
            after = remap[before];
          const code = issue(c, after);
          if (code) throw Error(code);
        } catch {
          invalid++;
          if (errors.length < 10)
            errors.push({
              sourceRow,
              id: row.id,
              field: c.field,
              code: "conversion",
              expected: c.type,
            });
          continue;
        }
        if (sample.length < 5)
          sample.push(Object.freeze({ id: row.id, before, after }));
        next.push(
          before === after ? row : Object.freeze({ ...row, [c.field]: after }),
        );
      }
      if (invalid) return rejected(count, errors, invalid);
      return review(count, sample, () =>
        session.replace(base, {
          columns: checked.columns,
          rows: Object.freeze(next),
        }),
      );
    },
  };
}

/** Map one explicit worksheet rectangle into records. ID cells must contain nonempty text. */
export type RecordMapping = Readonly<{
  sheetId: string;
  firstRow: number;
  rows: number;
  idColumn: number;
  fields: readonly Readonly<{ column: number; definition: StrictColumn }>[];
}>;
/**
 * Preview a new strict grid without modifying the source. Commit rejects a stale workbook.
 * Converts explicit text using parseField. Numeric date serials, cached formulas, errors
 * and implicit conversion of numbers to text require manual resolution.
 */
export function previewImport(
  editor: WorkbookEditor,
  mapping: RecordMapping,
): Conversion<SchemaSession, StrictRecord> {
  if (!mapping)
    return rejected(0, [
      { code: "bounds", field: "mapping", expected: "bounded source" },
    ]);
  const book = editor.getWorkbook();
  const sheet = book.sheets.find((s) => s.id === mapping.sheetId);
  const { firstRow, rows: count, idColumn, fields } = mapping;
  const valid = (n: number) => Number.isInteger(n) && n >= 0;
  if (
    !sheet ||
    !valid(firstRow) ||
    !valid(count) ||
    !count ||
    firstRow + count > 1048576 ||
    !Array.isArray(fields) ||
    !fields.length ||
    count * (fields.length + 1) > 2000000 ||
    ![idColumn, ...fields.map((f) => f?.column)].every(
      (n) => valid(n) && n < 16384,
    )
  )
    return rejected(0, [
      { code: "bounds", field: "mapping", expected: "bounded source" },
    ]);
  const checked = validateRecords(
    fields.map((f) => f.definition),
    [],
  );
  if (!checked.ok) return rejected(count, [checked.error]);
  const rows: StrictRecord[] = [],
    errors: ConversionError[] = [];
  const ids = new Set<string>();
  let invalid = 0;
  for (let sourceRow = firstRow; sourceRow < firstRow + count; sourceRow++) {
    const read = (column: number) =>
      readStoredCell(sheet, { row: sourceRow, column });
    const id = read(idColumn);
    if (typeof id !== "string" || !id.trim() || ids.has(id)) {
      invalid++;
      if (errors.length < 10)
        errors.push({
          sourceRow,
          sourceColumn: idColumn,
          field: "id",
          code: "invalidId",
          expected: "unique text",
        });
      continue;
    }
    ids.add(id);
    const row: Record<string, FieldValue> = Object.create(null);
    row.id = id;
    for (const [i, c] of checked.columns.entries()) {
      const sourceColumn = fields[i].column;
      const value = read(sourceColumn);
      try {
        if (typeof value === "object") throw Error();
        const v =
          typeof value === "string" ? parseField(c, value) : (value ?? null);
        if (issue(c, v)) throw Error();
        row[c.field] = v;
      } catch {
        invalid++;
        if (errors.length < 10)
          errors.push({
            sourceRow,
            sourceColumn,
            id,
            field: c.field,
            code: typeof value === "object" ? "protected" : "conversion",
            expected: c.type,
          });
        break;
      }
    }
    rows.push(Object.freeze(row) as StrictRecord);
  }
  if (invalid) return rejected(count, errors, invalid);
  return review(count, rows.slice(0, 5), () => {
    if (editor.getWorkbook() !== book) throw Error("Stale worksheet");
    return createSchemaSession({
      strict: true,
      columns: checked.columns,
      rows,
    });
  });
}
