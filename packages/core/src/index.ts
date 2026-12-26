export type Cell = Readonly<{ row: number; column: number }>;
export type EditorState = Readonly<{
  rows: number;
  columns: number;
  selection: Cell;
  data: SheetData | TableData;
}>;
export interface SpreadsheetConfig {
  rows?: number;
  columns?: number;
  initialData?: readonly (readonly string[])[];
}

export type SheetData = Readonly<{
  kind: "spreadsheet";
  cells: Readonly<Record<string, string | undefined>>;
}>;
export type Column = Readonly<{ field: string; title: string }>;
export type TableRow = Readonly<{ id: string; [key: string]: string }>;
export interface DataGridConfig {
  columns: readonly Column[];
  rows: readonly TableRow[];
}
export type TableData = Readonly<DataGridConfig & { kind: "table" }>;
export type Field = Readonly<{ id: string; field: string }>;
export function fieldAt(data: TableData, { row, column }: Cell): Field {
  return { id: data.rows[row].id, field: data.columns[column].field };
}
export function readCell({ data }: EditorState, cell: Cell) {
  return data.kind === "spreadsheet"
    ? (data.cells[address(cell)] ?? "")
    : (data.rows[cell.row][data.columns[cell.column].field] ?? "");
}

export function columnName(column: number) {
  if (!Number.isSafeInteger(column) || column < 0)
    throw new RangeError("Invalid column");
  let name = "";
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}
export function address({ row, column }: Cell) {
  return columnName(column) + (row + 1);
}

export interface Command<T> {
  readonly name: string;
  readonly payloadType?: (payload: T) => T;
}
export function createCommand<T>(name: string): Command<T> {
  return Object.freeze({ name });
}
export const SELECT_CELL_COMMAND = createCommand<Cell>("selectCell");
export const SORT_COMMAND = createCommand<{
  field: string;
  descending: boolean;
}>("sort");
export const SET_FIELD_COMMAND = createCommand<Field & { value: string }>(
  "setField",
);
export const SET_CELL_COMMAND = createCommand<Cell & { value: string }>(
  "setCell",
);

type Handler<T> = (payload: T) => boolean;
export interface Editor {
  getState(): EditorState;
  subscribe(listener: () => void): () => void;
  registerCommand<T>(command: Command<T>, handler: Handler<T>): () => void;
  dispatchCommand<T>(command: Command<T>, payload: NoInfer<T>): boolean;
}

export function createSpreadsheet({
  initialData = [],
  rows = Math.max(20, initialData.length),
  columns = initialData.reduce((max, row) => Math.max(max, row.length), 10),
}: SpreadsheetConfig = {}): Editor {
  if (
    ![rows, columns].every((n) => Number.isSafeInteger(n) && n > 0) ||
    initialData.length > rows ||
    initialData.some((row) => row.length > columns)
  ) {
    throw new RangeError(
      "Grid dimensions must be positive integers and fit the initial data",
    );
  }
  const cells: Record<string, string> = {};
  initialData.forEach((values, row) =>
    values.forEach((value, column) => {
      if (value !== "") cells[address({ row, column })] = value;
    }),
  );
  return createEditor(
    rows,
    columns,
    Object.freeze({ kind: "spreadsheet", cells: Object.freeze(cells) }),
  );
}

export function createDataGrid({ rows, columns }: DataGridConfig): Editor {
  const ids = new Set(rows.map((row) => row.id));
  const fields = new Set(columns.map((column) => column.field));
  if (
    !ids.size ||
    !fields.size ||
    ids.size !== rows.length ||
    fields.size !== columns.length ||
    fields.has("id") ||
    fields.has("") ||
    ids.has("")
  ) {
    throw new Error(
      "Provide rows with unique IDs and columns with unique fields other than id",
    );
  }
  if (
    rows.some((row) =>
      columns.some(
        ({ field }) =>
          !Object.hasOwn(row, field) || typeof row[field] !== "string",
      ),
    )
  ) {
    throw new Error("Each record must have a string value for every column");
  }
  return createEditor(
    rows.length,
    columns.length,
    Object.freeze({
      kind: "table",
      rows: Object.freeze(rows.map((row) => Object.freeze({ ...row }))),
      columns: Object.freeze(
        columns.map((column) => Object.freeze({ ...column })),
      ),
    }),
  );
}

function createEditor(
  rows: number,
  columns: number,
  data: EditorState["data"],
): Editor {
  let state: EditorState = Object.freeze({
    rows,
    columns,
    selection: Object.freeze({ row: 0, column: 0 }),
    data,
  });
  const listeners = new Set<() => void>();
  const handlers = new Map<object, Handler<never>[]>();
  function publish(change: Partial<Pick<EditorState, "selection" | "data">>) {
    state = Object.freeze({ ...state, ...change });
    for (const listener of [...listeners]) listener();
  }
  function contains({ row, column }: Cell) {
    return (
      Number.isInteger(row) &&
      Number.isInteger(column) &&
      row >= 0 &&
      column >= 0 &&
      row < rows &&
      column < columns
    );
  }
  const editor: Editor = {
    getState: () => state,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    registerCommand(command, handler) {
      const stack = handlers.get(command) ?? [];
      stack.unshift(handler);
      handlers.set(command, stack);
      return () => {
        const index = stack.indexOf(handler);
        if (index !== -1) stack.splice(index, 1);
        if (!stack.length && handlers.get(command) === stack)
          handlers.delete(command);
      };
    },
    dispatchCommand<T>(command: Command<T>, payload: NoInfer<T>) {
      // Each command object keys a stack with its own payload type.
      const stack = handlers.get(command) as Handler<T>[] | undefined;
      return stack?.slice().some((handle) => handle(payload)) ?? false;
    },
  };
  editor.registerCommand(SELECT_CELL_COMMAND, ({ row, column }) => {
    if (!contains({ row, column })) return false;
    if (state.selection.row !== row || state.selection.column !== column)
      publish({ selection: Object.freeze({ row, column }) });
    return true;
  });
  editor.registerCommand(SORT_COMMAND, ({ field, descending }) => {
    const { data, selection } = state;
    if (
      data.kind !== "table" ||
      !data.columns.some((column) => column.field === field)
    )
      return false;
    const selected = data.rows[selection.row];
    const rows = [...data.rows].sort(
      (a, b) => a[field].localeCompare(b[field]) * (descending ? -1 : 1),
    );
    publish({
      data: Object.freeze({ ...data, rows: Object.freeze(rows) }),
      selection: Object.freeze({ ...selection, row: rows.indexOf(selected) }),
    });
    return true;
  });
  editor.registerCommand(SET_FIELD_COMMAND, ({ id, field, value }) => {
    const { data } = state;
    if (
      data.kind !== "table" ||
      !data.columns.some((column) => column.field === field)
    )
      return false;
    const index = data.rows.findIndex((row) => row.id === id);
    if (index === -1) return false;
    if (data.rows[index][field] !== value) {
      const next = [...data.rows];
      next[index] = Object.freeze({ ...next[index], [field]: value });
      publish({ data: Object.freeze({ ...data, rows: Object.freeze(next) }) });
    }
    return true;
  });
  editor.registerCommand(SET_CELL_COMMAND, (cell) => {
    if (state.data.kind !== "spreadsheet" || !contains(cell)) return false;
    const key = address(cell);
    if ((state.data.cells[key] ?? "") !== cell.value) {
      const next = { ...state.data.cells };
      if (cell.value === "") delete next[key];
      else next[key] = cell.value;
      publish({
        data: Object.freeze({
          kind: "spreadsheet",
          cells: Object.freeze(next),
        }),
      });
    }
    return true;
  });
  return editor;
}
