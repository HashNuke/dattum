import { it, expect } from "vitest";
import {
  createSchemaSession,
  previewImport,
  createSpreadsheet,
  createWorkbook,
  createDataGrid,
} from "./src/index.js";
const field = { field: "stock", title: "Stock", type: "text" } as const;
const number = { ...field, type: "number" } as const;
const config = {
  strict: true,
  columns: [field],
  rows: ["2", "10", "unknown"].map((stock, i) => ({ id: String(i), stock })),
} as const;
it("blocks invalid conversions, commits once and undoes schema and data together", () => {
  const grid = createSchemaSession(config);
  const invalid = grid.previewColumn(number);
  expect(invalid).toMatchObject({
    ok: false,
    rejected: 1,
    count: 3,
    errors: [{ id: "2", sourceRow: 2, field: "stock" }],
  });
  expect(grid.getState().revision).toBe(0);
  grid.setField({ id: "2", field: "stock", value: "12" });
  const next = grid.previewColumn(number);
  if (!next.ok) throw Error();
  expect(next.sample[0]).toMatchObject({ before: "2", after: 2 });
  expect(grid.getField({ id: "0", field: "stock" })).toBe("2");
  expect(next.commit()).toBe(2);
  expect(() => next.commit()).toThrow();
  expect(grid.getState().schemaRevision).toBe(1);
  expect(grid.getState().rows.map((r) => r.stock)).toEqual([2, 10, 12]);
  expect(grid.undo()).toBe(true);
  expect(grid.getState().columns[0].type).toBe("text");
  expect(grid.getState().rows.map((r) => r.stock)).toEqual(["2", "10", "12"]);
  expect(grid.getState().schemaRevision).toBe(2);
  grid.redo();
  expect(grid.getState().schemaRevision).toBe(3);
  expect(createDataGrid(config)).not.toHaveProperty("previewColumn");
});
it("invalidates previews on data and schema changes and cancellation", () => {
  const grid = createSchemaSession({
    ...config,
    rows: config.rows.slice(0, 2),
  });
  const proposal = () => {
    const p = grid.previewColumn(number);
    if (!p.ok) throw Error();
    return p;
  };
  const first = proposal();
  first.cancel();
  expect(() => first.commit()).toThrow();
  const second = proposal();
  grid.setField({ id: "0", field: "stock", value: "9" });
  expect(() => second.commit()).toThrow(/Stale/);
  const third = proposal();
  proposal().commit();
  expect(() => third.commit()).toThrow(/Stale/);
});
it("keeps stable IDs across label changes and requires explicit option remaps", () => {
  const a = { id: "a", label: "Alpha" },
    b = { id: "b", label: "Beta" };
  const c = {
    field: "state",
    title: "Status",
    type: "singleSelect",
    options: [a, b],
  } as const;
  const grid = createSchemaSession({
    strict: true,
    columns: [c],
    rows: [{ id: "1", state: "a" }],
  });
  const rename = grid.previewColumn({
    ...c,
    options: [{ ...a, label: "Ready" }, b],
  });
  if (!rename.ok) throw Error();
  rename.commit();
  expect(grid.getField({ id: "1", field: "state" })).toBe("a");
  expect(grid.previewColumn({ ...c, options: [b] }).ok).toBe(false);
  const remap = grid.previewColumn({ ...c, options: [b] }, { a: "b" });
  if (!remap.ok) throw Error();
  remap.commit();
  expect(grid.getField({ id: "1", field: "state" })).toBe("b");
});
it("maps a worksheet with explicit record IDs without mutating its source and diagnoses ambiguous cells", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Inventory",
        cells: [
          { row: 1, column: 0, value: "001" },
          { row: 1, column: 1, value: "12" },
          { row: 2, column: 0, value: "002" },
          { row: 2, column: 1, value: { formula: "1+2", cached: 3 } },
        ],
      },
    ]),
  });
  const source = editor.getWorkbook();
  const mapping = {
    sheetId: "s",
    firstRow: 1,
    rows: 1,
    idColumn: 0,
    fields: [{ column: 1, definition: number }],
  };
  expect(previewImport(editor, { ...mapping, rows: 2 })).toMatchObject({
    ok: false,
    errors: [{ sourceRow: 2, sourceColumn: 1, code: "protected" }],
  });
  const p = previewImport(editor, mapping);
  if (!p.ok) throw Error();
  const grid = p.commit();
  expect(grid.getField({ id: "001", field: "stock" })).toBe(12);
  expect(editor.getWorkbook()).toBe(source);
  const stale = previewImport(editor, mapping);
  if (!stale.ok) throw Error();
  editor.apply(0, [{ sheetId: "s", row: 1, column: 1, value: "13" }]);
  expect(() => stale.commit()).toThrow(/Stale/);
});
it("preserves redo on a no-op, blocks invalid remaps and diagnoses malformed source mapping", () => {
  const c = {
    field: "stock",
    title: "Stock",
    type: "singleSelect",
    nullable: true,
    options: [
      { id: "s", label: "Sent" },
      { id: "b", label: "Backlog" },
    ],
  } as const;
  const grid = createSchemaSession({
    strict: true,
    columns: [c],
    rows: [{ id: "1", stock: "s" }],
  });
  grid.setField({ id: "1", field: "stock", value: "b" });
  grid.undo();
  const before = grid.getState();
  const noop = grid.previewColumn(c);
  if (!noop.ok) throw Error();
  expect(noop.commit()).toBe(2);
  expect(grid.getState()).toBe(before);
  expect(
    grid.previewColumn({ ...c, options: [c.options[1]] }, { s: null } as never)
      .ok,
  ).toBe(false);
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
  });
  expect(
    previewImport(editor, {
      sheetId: "s",
      idColumn: 0,
      firstRow: 0,
      rows: 1,
      fields: [null] as never,
    }).ok,
  ).toBe(false);
});
