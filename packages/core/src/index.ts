import { sameCell } from "./geometry.js";
import { writable } from "./formatters.js";
import { changeFeed, type ChangeSource, type ValueChange } from "./changes.js";
export type {
  ChangeSource,
  ChangeSet,
  SheetDelta,
  ValueChange,
  ChangeTarget,
} from "./changes.js";
import { records, type StrictGrid, type StrictConfig } from "./strict-grid.js";
import type { StrictColumn } from "./schema.js";
export {
  SET_TYPED_FIELD_COMMAND,
  SchemaError,
  type StrictGrid,
  type StrictConfig,
  type StrictSnapshot,
  type RecordSession,
  type FieldWrite,
  type FieldResult,
} from "./strict-grid.js";
import { commands } from "./commands.js";
import { workbookEditor, type WorkbookEditor } from "./transactions.js";
import type { Workbook } from "./workbook.js";
export {
  parseCellEdit,
  type WorkbookEditor,
  type CellWrite,
  type FormulaWrite,
  type CellChange,
  type WorkbookValidator,
} from "./transactions.js";
/** A zero-based position in the current view. A table sort can change its record. */
export type Cell = Readonly<{ row: number; column: number }>;
/** Immutable editor snapshot. Read data.kind before accessing mode-specific fields. */
export type EditorState = Readonly<{
  rows: number;
  columns: number;
  selection: Cell;
  sort?: Readonly<{ field: string; descending: boolean }>;
  data: SheetData | TableData;
}>;
/** Optional dimensions and initial values for a single sheet. */
export interface SpreadsheetConfig {
  rows?: number;
  columns?: number;
  initialData?: readonly (readonly string[])[];
}

/** Sparse spreadsheet values keyed by A1 addresses. Empty cells have no entry. */
export type SheetData = Readonly<{
  kind: "spreadsheet";
  cells: Readonly<Record<string, string | undefined>>;
}>;
/** A displayed table column identified by its unique field key. */
export type Column = Readonly<{ field: string; title: string }>;
/** A record with a stable string ID and string values for all configured fields. */
export type TableRow = Readonly<{ id: string; [key: string]: string }>;
/** Nonempty columns and records. The id field is reserved for record identity. */
export interface DataGridConfig {
  strict?: false;
  columns: readonly Column[];
  rows: readonly TableRow[];
}
/** Records and configured columns in the current table order. */
export type TableData = Readonly<DataGridConfig & { kind: "table" }>;
/** A stable record and field pair suitable for writes after sorting. */
export type Field = Readonly<{ id: string; field: string }>;
/** Resolve an in-bounds table position to a stable record and field. */
export function fieldAt(data: TableData, { row, column }: Cell): Field {
  return { id: data.rows[row].id, field: data.columns[column].field };
}
/** Read a string at an in-bounds position. Blank spreadsheet cells return an empty string. */
export function readCell({ data }: EditorState, cell: Cell) {
  return data.kind === "spreadsheet"
    ? (data.cells[address(cell)] ?? "")
    : (data.rows[cell.row][data.columns[cell.column].field] ?? "");
}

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
/** Format a zero-based cell as an A1 address. */
export function address({ row, column }: Cell) {
  return columnName(column) + (row + 1);
}

/** A typed dispatch token. Identity is by object instance, even for equal names. */
export interface Command<T> {
  readonly name: string;
  /** Type-only marker binding the payload to the command token. */
  readonly payloadType?: (payload: T) => T;
}
/** Create one shared token for registration and dispatch. The name is diagnostic. */
export function createCommand<T>(name: string): Command<T> {
  return Object.freeze({ name });
}
/** Select a valid position in either editor mode. */
export const SELECT_CELL_COMMAND =
  /* @__PURE__ */ createCommand<Cell>("selectCell");
/** Restore record source order without discarding changes or moving the selected ID. */
export const RESET_SORT_COMMAND =
  /* @__PURE__ */ createCommand<void>("resetSort");
/** Sort table strings using locale comparison and follow the selected record by ID. */
export const SORT_COMMAND = /* @__PURE__ */ createCommand<{
  field: string;
  descending: boolean;
}>("sort");
/** Change an existing table field by record ID and configured field key. */
export const SET_FIELD_COMMAND = /* @__PURE__ */ createCommand<
  Field & { value: string }
>("setField");
/** Write a spreadsheet string. An empty string clears the cell. */
export const SET_CELL_COMMAND = /* @__PURE__ */ createCommand<
  Cell & { value: string }
>("setCell");

type Handler<T> = (payload: T) => boolean;
/** A headless editor with synchronous commands and immutable snapshots. */
export interface Editor extends ChangeSource {
  /** Read the current snapshot. Its identity changes on publication. */
  getState(): EditorState;
  /** Register a synchronous change listener and return an unsubscribe function. */
  subscribe(listener: () => void): () => void;
  /** Register a handler and return cleanup. Newest handlers run first until one returns true. */
  registerCommand<T>(command: Command<T>, handler: Handler<T>): () => void;
  /** Return true if a handler consumed the command, including a handled no-op. */
  dispatchCommand<T>(command: Command<T>, payload: NoInfer<T>): boolean;
}

/**
 * Open a workbook for revisioned editing, with the same validation, commands
 * and history as `createSpreadsheet({ workbook })`. A workbook-only host can
 * use this entry point to omit the standalone string grid from its bundle.
 * @example
 * ```ts
 * const book = createWorkbook([{ id: "s", name: "Sales" }]);
 * const editor = createWorkbookEditor(book);
 * editor.apply(0, [{ sheetId: "s", row: 0, column: 0, value: 42 }]);
 * ```
 */
export function createWorkbookEditor(workbook: Workbook): WorkbookEditor {
  // Do not forward extra JS arguments to the internal capability installer.
  return workbookEditor(workbook);
}

/** Open an immutable document from createWorkbook or importXlsx for revisioned editing. */
export function createSpreadsheet(config: {
  workbook: Workbook;
}): WorkbookEditor;
/**
 * Create a sheet with at least 20 rows and 10 columns by default, growing to fit the input.
 * @throws RangeError if explicit dimensions are invalid or too small.
 * @example
 * ```ts
 * const editor = createSpreadsheet({ initialData: [["Tea", "12"]] });
 * editor.dispatchCommand(SET_CELL_COMMAND, { row: 0, column: 1, value: "18" });
 * ```
 */
export function createSpreadsheet(config?: SpreadsheetConfig): Editor;
export function createSpreadsheet(
  config: SpreadsheetConfig | { workbook: Workbook } = {},
): Editor | WorkbookEditor {
  if ("workbook" in config) return createWorkbookEditor(config.workbook);
  const {
    initialData = [],
    rows = Math.max(20, initialData.length),
    columns = initialData.reduce((max, row) => Math.max(max, row.length), 10),
  } = config;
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
  return sheetCommands(
    createEditor(
      rows,
      columns,
      Object.freeze({ kind: "spreadsheet", cells: Object.freeze(cells) }),
    ),
  );
}

/** Create a fixed-schema grid. Throws SchemaError for an invalid schema or row. */
export function createDataGrid<const C extends readonly StrictColumn[]>(
  config: StrictConfig<C>,
): StrictGrid<C>;
/**
 * Create a record grid with stable identities across sorts.
 * @throws Error for invalid IDs, columns or missing string fields.
 * @example
 * ```ts
 * const grid = createDataGrid({
 *   columns: [{ field: "item", title: "Item" }],
 *   rows: [{ id: "p1", item: "Tea" }],
 * });
 * ```
 */
export function createDataGrid(config: DataGridConfig): Editor;
export function createDataGrid(
  config:
    | DataGridConfig
    | {
        strict: true;
        columns: readonly StrictColumn[];
        rows: readonly unknown[];
      },
): Editor | StrictGrid {
  if (config.strict === true) return records(config).grid;
  const { rows, columns } = config;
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
  return recordCommands(
    createEditor(
      rows.length,
      columns.length,
      Object.freeze({
        kind: "table",
        rows: Object.freeze(rows.map((row) => Object.freeze({ ...row }))),
        columns: Object.freeze(
          columns.map((column) => Object.freeze({ ...column })),
        ),
      }),
    ),
  );
}

function createEditor(
  rows: number,
  columns: number,
  data: EditorState["data"],
) {
  let state: EditorState = Object.freeze({
    rows,
    columns,
    selection: Object.freeze({ row: 0, column: 0 }),
    data,
  });
  const listeners = new Set<() => void>();

  const feed = changeFeed();
  let revision = 0;
  function publish(
    change: Partial<Pick<EditorState, "selection" | "data" | "sort">>,
    write?: ValueChange,
  ) {
    state = Object.freeze({ ...state, ...change });
    if (write)
      feed.emit({ origin: "apply", revision: ++revision, changes: [write] });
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
    subscribeChanges: feed.subscribeChanges,
    getChangeRevision: () => revision,
    getState: () => state,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    ...commands(() => writable(editor)),
  };
  editor.registerCommand(SELECT_CELL_COMMAND, ({ row, column }) => {
    if (!contains({ row, column })) return false;
    if (!sameCell(state.selection, { row, column }))
      publish({ selection: Object.freeze({ row, column }) });
    return true;
  });
  return { editor, publish, contains };
}

// Only install handlers for the selected data model. The private publisher
// stays in this module and subscriptions still observe one immutable snapshot.
function recordCommands({ editor, publish }: ReturnType<typeof createEditor>) {
  const read = editor.getState;
  const { data } = read();
  // Store only ranks. Reset must retain current field values after a sort.
  const rank = new Map(
    data.kind === "table" ? data.rows.map((r, i) => [r.id, i] as const) : [],
  );
  function ordered(
    data: TableData,
    sort: EditorState["sort"],
    write?: ValueChange,
  ) {
    const { selection } = read();
    const selected = data.rows[selection.row];
    const rows = [...data.rows].sort((a, b) => {
      const order = sort
        ? a[sort.field].localeCompare(b[sort.field]) *
          (sort.descending ? -1 : 1)
        : 0;
      return order || rank.get(a.id)! - rank.get(b.id)!;
    });
    publish(
      {
        data: Object.freeze({ ...data, rows: Object.freeze(rows) }),
        selection: Object.freeze({
          ...selection,
          row: rows.indexOf(selected),
        }),
        sort,
      },
      write,
    );
    return true;
  }
  editor.registerCommand(RESET_SORT_COMMAND, () => {
    const { data, sort } = read();
    return data.kind === "table" && (!sort || ordered(data, undefined));
  });
  editor.registerCommand(SORT_COMMAND, ({ field, descending }) => {
    const { data } = read();
    if (data.kind !== "table" || !data.columns.some((c) => c.field === field))
      return false;
    return ordered(data, Object.freeze({ field, descending }));
  });
  editor.registerCommand(SET_FIELD_COMMAND, ({ id, field, value }) => {
    const { data, sort } = read();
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
      const write = { id, field, previous: data.rows[index][field], value };
      if (sort?.field === field)
        return ordered({ ...data, rows: next }, sort, write);
      publish(
        { data: Object.freeze({ ...data, rows: Object.freeze(next) }) },
        write,
      );
    }
    return true;
  });
  return editor;
}

function sheetCommands({
  editor,
  publish,
  contains,
}: ReturnType<typeof createEditor>) {
  const read = editor.getState;
  editor.registerCommand(SET_CELL_COMMAND, (cell) => {
    const { row, column } = cell;
    if (!contains({ row, column })) return false;
    // A caller-supplied accessor may dispatch another edit. Snapshot after it.
    const { value } = cell;
    const { data } = read();
    if (data.kind !== "spreadsheet") return false;
    const key = address({ row, column });
    if ((data.cells[key] ?? "") !== value) {
      const next = { ...data.cells };
      if (value === "") delete next[key];
      else next[key] = value;
      publish(
        {
          data: Object.freeze({
            kind: "spreadsheet",
            cells: Object.freeze(next),
          }),
        },
        {
          row,
          column,
          previous: data.cells[key],
          value: next[key],
        },
      );
    }
    return true;
  });
  return editor;
}

export * from "./presenter.js";
export {
  createWorkbook,
  readStoredCell,
  storedCells,
  parseAddress,
  type Scalar,
  type StoredValue,
  type StoredCell,
  type Worksheet,
  type Workbook,
  type SheetSource,
} from "./workbook.js";
export {
  projectWorksheet,
  projectWorksheetOrder,
  type WorksheetArea,
  type WorksheetOrder,
  type WorksheetWindow,
  type WorksheetView,
} from "./worksheet.js";
export {
  createWorkbookPresenter,
  selectionAddress,
  type WorkbookPresenter,
  type WorkbookPresenterOptions,
} from "./workbook-presenter.js";
export type {
  TransactionRequest,
  TransactionReceipt,
  TransactionPreview,
  Diagnostic,
  Transactions,
} from "./proposals.js";
export { previewPaste, rectangle, type PasteRequest } from "./paste.js";
export {
  validateRecords,
  parseField,
  formatField,
  type FieldValue,
  type FieldIssue,
  type FieldFailure,
  type StrictColumn,
  type SelectOption,
  type ColumnValue,
  type StrictRecord,
} from "./schema.js";
export {
  createRecordPresenter,
  type RecordPresenter,
} from "./strict-presenter.js";
export {
  createSchemaSession,
  previewImport,
  type Conversion,
  type ConversionError,
  type ConversionSample,
  type SchemaSession,
  type RecordMapping,
} from "./migration.js";
export { selectionBand, type SelectionBand } from "./selection.js";
export { copySelection } from "./copy.js";
export {
  copyWorksheetText,
  registerCopyPolicy,
  type CopyView,
  type CopyOptions,
  type CopyTarget,
} from "./copy-workbook.js";
export {
  createDirtyTracker,
  type DirtyRow,
  type DirtyTracker,
  type SaveCheckpoint,
} from "./dirty.js";

export type {
  CellFormatter,
  CellFormatters,
  FormatTarget,
  FormatContext,
  FormatText,
} from "./formatters.js";
export * from "./presence.js";
export {
  createAgentReader,
  type AgentTable,
  type AgentAccess,
  type ScanLimits,
  type AgentLiteral,
  type ReadRange,
  type GroupQuery,
  type ReadFailure,
  type AgentPage,
} from "./agent-reader.js";
export * from "./agent-writes.js";
export {
  parseFormula,
  inspectExpression,
  type ReferencePoint,
  type FormulaReference,
  type Expression,
  type ParsedFormula,
} from "./expression.js";
export {
  highlightFormula,
  type FormulaHighlight,
} from "./formula-highlight.js";
export { copyFormula, type FormulaCell } from "./references.js";
export { createCalculation, type Calculation } from "./calculation.js";
export type {
  DependencyArea,
  DependencyAccess,
  DependencyQuery,
  DependencyMatch,
  DependencyPage,
  DependencyUpdate,
} from "./dependencies.js";
export type {
  Insertion,
  Retarget,
  ReferencePolicy,
  FormulaDiff,
  ReferencePreview,
  ReferenceActions,
} from "./structural.js";
export {
  formatNumber,
  numberFormats,
  type NumberFormatCode,
} from "./numbers.js";
export { numberFormatAt, type FormatRange } from "./styles.js";
export {
  appearanceAt,
  fontFamilies,
  fontSizes,
  type CellAppearance,
} from "./appearance.js";
export {
  mergeAt,
  columnWidthAt,
  type ColumnWidth,
  type Merge,
  type Layout,
  type LayoutEdit,
} from "./layout.js";
export { conditionalStyle, type ConditionalRule } from "./conditions.js";
export type { TableDefinition, WorkbookTable } from "./tables.js";
export {
  createTableSource,
  type TableSnapshot,
  type SourceRecord,
  type TableView,
} from "./table-source.js";
export {
  buildPivot,
  type PivotKey,
  type PivotDefinition,
  type PivotCell,
  type PivotReport,
} from "./pivot.js";
export * from "./menus.js";
export { filterRecords, type ColumnFilter } from "./filter.js";
export { homeRibbon } from "./ribbon.js";
export * from "./filter-view.js";
export * from "./authority.js";
export { fontTools, paintColors } from "./font-tools.js";
export {
  createAuthoredWorkbook,
  type WorkbookEntry,
  type FormulaEntry,
} from "./authored.js";
export type { SheetCreation } from "./sheet-creation.js";
export { sheetCommand } from "./sheet-command.js";
export { numberTools } from "./number-tools.js";
export {
  viewTools,
  type WorksheetZoom,
  type WorksheetDisplay,
} from "./view-tools.js";

export type { FormulaInput } from "./formula-input.js";
export {
  reviewDeletion,
  type DeletionReview,
  type DeletionSummary,
} from "./deletion.js";
export type { DeletionExample, DeletionImpact } from "./delete-plan.js";
export type { LineDeletion } from "./delete-references.js";
export type { DeletionGeometry } from "./delete-geometry.js";
export { deletionTools, type DeletionOptions } from "./deletion-tools.js";
export { insertionTools } from "./insertion-tools.js";
export { cellTools } from "./cell-tools.js";
export { formulaTools } from "./formula-tools.js";
export {
  createFormulaTrace,
  type FormulaTrace,
  type FormulaTraceOptions,
  type FormulaTracePage,
  type FormulaTraceReview,
  type TraceDirection,
  type TraceMatch,
} from "./formula-trace.js";

export {
  createWorksheetList,
  type WorksheetListOptions,
} from "./worksheet-list.js";

export {
  createWorksheetTables,
  type WorksheetTables,
  type WorksheetTableField,
  type WorksheetTableOptions,
} from "./worksheet-tables.js";
export {
  createWorksheetPivot,
  type WorksheetPivot,
  type WorksheetPivotReport,
  type PivotDetails,
} from "./worksheet-pivot.js";
export type {
  WorksheetPivotSource,
  WorksheetPivotField,
} from "./pivot-source.js";
export {
  createWorksheetChanges,
  type ChangedCell,
  type WorksheetChanges,
  type WorksheetChangeSource,
} from "./worksheet-changes.js";
export {
  reviewConditionalFormatting,
  type ConditionalReview,
  type ConditionalDraft,
  type ReviewedCondition,
} from "./conditional-review.js";
export {
  createDeadlines,
  type DeadlineClock,
  type Deadlines,
} from "./deadlines.js";
export {
  createFeedback,
  type Confirmation,
  type ConfirmationRequest,
  type ConfirmationAnswer,
  type FeedbackMessage,
  type Feedback,
  type FeedbackOptions,
} from "./feedback.js";
export { reviewMerge, type MergeSummary, type MergeReview } from "./merge.js";
export { reviewedMerge, type MergeOptions } from "./merge-action.js";
export { sheetLabels, worksheetTabs } from "./sheet-labels.js";

export {
  parseCellDestination,
  resolveDestination,
  type WorksheetDestination,
} from "./destination.js";
export { createNameBox, type NameBoxState } from "./name-box.js";
