import {
  createDataGrid,
  createSpreadsheet,
  SELECT_CELL_COMMAND,
  SET_CELL_COMMAND,
  SET_FIELD_COMMAND,
  SORT_COMMAND,
  type Editor,
  type TableRow,
} from "@dattam/core";

export type Mode = "spreadsheet" | "table";
export const names = [
  "core.create",
  "core.edit",
  "core.navigate",
  "table.sort",
] as const;
export type Scenario = {
  mode: Mode;
  name: (typeof names)[number];
  listeners: number;
  operations: number;
};
const fields = [
  "key",
  "label",
  "category",
  "quantity",
  "price",
  "flag",
  "note",
  "blank",
];
export const columns = fields.map((field) => ({ field, title: field }));

/** Stream FNV-1a over the fixture's ASCII JSON rows, avoiding one giant string. */
export function hash(value: string, code = 2166136261) {
  for (let i = 0; i < value.length; i++)
    code = Math.imul(code ^ value.charCodeAt(i), 16777619);
  return code >>> 0;
}
function hex(code: number) {
  return code.toString(16).padStart(8, "0");
}

/** Generate the same shuffled data for both modes without touching Math.random. */
export function fixture(count: number, seed: number) {
  if (
    !Number.isInteger(count) ||
    count < 101 ||
    count > 100000 ||
    !Number.isInteger(seed) ||
    seed < 0 ||
    seed > 0xffffffff
  )
    throw new RangeError("Expected 101–100000 rows and a uint32 seed");
  // Mulberry32 and Fisher–Yates. Unique padded labels make lexical order unambiguous.
  let state = seed;
  function random() {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t ^= t + Math.imul(t ^ (t >>> 7), 61 | t);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  }
  const sorted = Array.from({ length: count }, (_, i) => [
    "r" + i,
    "Item " + String(i).padStart(6, "0"),
    "group" + (i % 8),
    String(i % 31),
    ((i % 999) / 100).toFixed(2),
    String(i % 2 === 0),
    "Note " + i,
    "",
  ]);
  const matrix = sorted.slice();
  for (let i = count - 1; i > 0; i--) {
    const j = Math.floor(random() * (i + 1));
    [matrix[i], matrix[j]] = [matrix[j], matrix[i]];
  }
  let code = 2166136261;
  const rows = matrix.map((values) => {
    code = hash(JSON.stringify(values), code);
    const row: { id: string; [key: string]: string } = { id: values[0] };
    fields.forEach((f, i) => (row[f] = values[i]));
    return row;
  });
  return { matrix, sorted, rows, digest: hex(code) };
}
type Fixture = ReturnType<typeof fixture>;

/** Enumerate the measured operations and subscriber loads for one editor. */
export function cases(mode: Mode): Scenario[] {
  const specs: Scenario[] = [
    { mode, name: "core.create", listeners: 0, operations: 1 },
  ];
  for (const listeners of [0, 1, 20]) {
    specs.push(
      { mode, name: "core.edit", listeners, operations: 2 },
      { mode, name: "core.navigate", listeners, operations: 100 },
    );
  }
  if (mode === "table")
    specs.push({ mode, name: "table.sort", listeners: 0, operations: 2 });
  return specs;
}

function write(
  editor: Editor,
  mode: Mode,
  row: number,
  id: string,
  value: string,
) {
  return mode === "table"
    ? editor.dispatchCommand(SET_FIELD_COMMAND, {
        id,
        field: "quantity",
        value,
      })
    : editor.dispatchCommand(SET_CELL_COMMAND, { row, column: 3, value });
}

/** Prepare a fresh editor per sample. Only execute() belongs in the timed interval. */
export function prepare(input: Fixture, spec: Scenario) {
  const { mode, name } = spec;
  const create = () =>
    mode === "table"
      ? createDataGrid({ columns, rows: input.rows })
      : createSpreadsheet({ columns: 8, initialData: input.matrix });
  const ready = name === "core.create" ? undefined : create();
  const row = Math.floor(input.rows.length / 2);
  const id = input.rows[row].id;
  let notifications = 0;
  const cleanups = ready
    ? Array.from({ length: spec.listeners }, () =>
        ready.subscribe(() => {
          notifications++;
        }),
      )
    : [];
  return {
    execute() {
      const editor = ready ?? create();
      if (name === "core.edit") {
        if (!write(editor, mode, row, id, "501"))
          throw Error("First edit rejected");
        if (!write(editor, mode, row, id, "502")) throw Error("Edit rejected");
      } else if (name === "core.navigate") {
        for (let i = 1; i <= 100; i++)
          if (
            !editor.dispatchCommand(SELECT_CELL_COMMAND, { row: i, column: 0 })
          )
            throw Error("Navigation rejected");
      } else if (name === "table.sort") {
        if (
          !editor.dispatchCommand(SORT_COMMAND, {
            field: "label",
            descending: false,
          })
        )
          throw Error("Sort rejected");
        if (!write(editor, mode, row, id, "502")) throw Error("Edit rejected");
      }
      return { editor, notifications };
    },
    dispose() {
      for (const off of cleanups) off();
    },
  };
}

/** Check all cells against the generator's independent expected order after timing. */
export function check(
  input: Fixture,
  spec: Scenario,
  result: { editor: Editor; notifications: number },
) {
  const { editor, notifications } = result;
  const { data, selection, rows, columns } = editor.getState();
  const sorting = spec.name === "table.sort";
  const middle = Math.floor(input.rows.length / 2);
  const changed = input.rows[middle].id;
  const expectedRow = sorting
    ? Number(input.rows[0].id.slice(1))
    : spec.name === "core.navigate"
      ? 100
      : 0;
  if (
    data.kind !== spec.mode ||
    rows !== input.rows.length ||
    columns !== 8 ||
    selection.row !== expectedRow ||
    selection.column !== 0 ||
    notifications !== spec.operations * spec.listeners
  )
    throw Error("Invalid dimensions, selection or notifications");
  if (
    data.kind === "table"
      ? data.rows.length !== rows ||
        data.columns.length !== fields.length ||
        data.columns.some(({ field }, i) => field !== fields[i])
      : Object.keys(data.cells).length !== rows * 7
  )
    throw Error("Invalid storage shape");
  const expected = sorting ? input.sorted : input.matrix;
  let code = hash(
    JSON.stringify([spec, selection.row, selection.column, notifications]),
  );
  for (let r = 0; r < rows; r++) {
    const values = expected[r];
    const record: TableRow | undefined =
      data.kind === "table" ? data.rows[r] : undefined;
    if (data.kind === "table" && record?.id !== values[0])
      throw Error("Unexpected record ID at row " + r);
    const actual = fields.map((field, c) => {
      const value =
        data.kind === "table"
          ? record?.[field]
          : (data.cells[String.fromCharCode(65 + c) + (r + 1)] ?? "");
      const edited =
        (sorting || spec.name === "core.edit") &&
        values[0] === changed &&
        c === 3;
      if (value !== (edited ? "502" : values[c]))
        throw Error("Unexpected " + field + " at row " + r);
      return value;
    });
    code = hash(JSON.stringify(actual), code);
  }
  // Probe a no-op separately so the timed batch only contains real changes.
  const snapshot = editor.getState();
  let published = false;
  const stop = editor.subscribe(() => {
    published = true;
  });
  try {
    const value =
      sorting || spec.name === "core.edit" ? "502" : input.matrix[middle][3];
    if (
      !write(editor, spec.mode, middle, changed, value) ||
      published ||
      snapshot !== editor.getState()
    )
      throw Error("No-op edit changed state or was rejected");
  } finally {
    stop();
  }
  return hex(code);
}
