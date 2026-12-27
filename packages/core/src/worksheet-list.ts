import { entryPermission } from "./authored.js";
import { copySheetRows, workbookValue } from "./copy-workbook.js";
import {
  createFilterView,
  type FilterRow,
  type FilterSource,
  type FilterView,
} from "./filter-view.js";
import { formulaSession } from "./formula-session.js";
import { columnName, type WorkbookPresenter } from "./index.js";
import { intersects } from "./layout.js";
import { rectangle } from "./paste.js";
import {
  visibleSheetById,
  blockIndex,
  parseAddress,
  readStoredCell,
  type Worksheet,
} from "./workbook.js";

type State = ReturnType<WorkbookPresenter["getSnapshot"]>;
type Field = FilterSource["fields"][number];
const display = {
  format: "tsv",
  representation: "display",
  safe: true,
  headers: false,
  formulas: false,
} as const;

/** A finite range on the active worksheet. Set header to false to use worksheet letters. */
export type WorksheetListOptions = Readonly<{
  /** A local, inclusive rectangle in top-left to bottom-right order, such as B2:F20. */
  range: string;
  /** Treat the first row as unique literal labels. Exclude it from data rows. */
  header: boolean;
}>;

export function listArea(
  sheet: Worksheet,
  { range, header }: WorksheetListOptions,
) {
  if (
    typeof header !== "boolean" ||
    typeof range !== "string" ||
    !/^[a-z]{1,3}[1-9]\d{0,6}:[a-z]{1,3}[1-9]\d{0,6}$/i.test(range)
  )
    throw Error(
      "Enter a local range such as A1:G9 and choose whether it has headers.",
    );
  const [first, last] = range.toUpperCase().split(":").map(parseAddress);
  const area = rectangle(first, last);
  const count = area.rows - Number(header);
  if (first.row > last.row || first.column > last.column || !count)
    throw Error("Start at the top left and include at least one data row.");
  if (
    count > 100000 ||
    area.columns > 256 ||
    area.rows * area.columns > 1000000
  )
    throw RangeError(
      "Choose up to 100,000 data rows, 256 columns and one million cells including headers.",
    );
  if (last.row >= sheet.rows || last.column >= sheet.columns)
    throw RangeError("Choose a range within the used rows and columns.");
  return area;
}

function readList(
  state: State,
  sheet: Worksheet,
  area: ReturnType<typeof listArea>,
  header: boolean,
) {
  const { row, column, columns, rows } = area;
  if (
    state.book.layout?.some(
      (m) =>
        m.kind === "merge" && m.sheetId === sheet.id && intersects(m, area),
    )
  )
    throw Error("The range includes merged cells. Unmerge them first.");
  const names = new Set<string>();
  const labels = Array.from({ length: columns }, (_, i) => {
    const value = header
      ? readStoredCell(sheet, { row, column: column + i })
      : columnName(column + i);
    if (
      typeof value !== "string" ||
      !value.trim() ||
      value.length > 128 ||
      names.has(value.trim().toUpperCase())
    )
      throw Error("Use unique text headers of 1–128 characters.");
    names.add(value.trim().toUpperCase());
    return value;
  });
  const types: (Field["type"] | undefined)[] = new Array(columns);
  const blocked: (string | undefined)[] = new Array(columns);
  const records: FilterRow[] = [];
  let calculated = false;
  for (let r = row + Number(header); r < row + rows; r++) {
    const values: FilterRow["values"][number][] = [];
    for (let i = 0; i < columns; i++) {
      const at = { sheetId: sheet.id, row: r, column: column + i };
      const value = readStoredCell(sheet, at);
      if (typeof value === "object") {
        const formula = "formula" in value;
        calculated ||= formula;
        const scalar = formula ? state.calculated!(at) : value;
        values.push(typeof scalar === "object" ? scalar.error : scalar);
        if (formula)
          blocked[i] = "Formula column. Edit the source cells on the sheet.";
        else blocked[i] ??= "Column contains an error.";
      } else {
        values.push(value);
        if (value === undefined || value === "") continue;
        const type =
          typeof value === "string"
            ? "text"
            : typeof value === "number"
              ? "number"
              : "boolean";
        types[i] ??= type;
        if (types[i] !== type)
          blocked[i] ??= "Mixed data types. Use one type per column.";
      }
    }
    records.push(
      Object.freeze({ id: String(r + 1), values: Object.freeze(values) }),
    );
  }
  const fields: Field[] = labels.map((label, i) => ({
    field: label.trim(),
    column: columnName(column + i),
    type: types[i] ?? "text",
    blocked:
      blocked[i] ??
      (types[i] ? undefined : "Empty column. Enter values on the sheet first."),
  }));
  return { labels, fields, records: Object.freeze(records), calculated };
}

// The immutable editor shares unchanged blocks and rows. Compare just the
// cells in changed rows so editing an unrelated column avoids a new sort.
// Formula results can depend on cells outside the rectangle, even on another
// sheet, so only scalar regions are eligible for this shortcut.
function sameCells(
  previous: Worksheet,
  next: Worksheet,
  area: ReturnType<typeof listArea>,
) {
  if (previous === next) return true;
  for (let row = area.row; row < area.row + area.rows; row++) {
    const block = blockIndex(row);
    const a = previous.blocks[block],
      b = next.blocks[block];
    if (a === b || a?.[row] === b?.[row]) continue;
    for (let i = area.column; i < area.column + area.columns; i++)
      if (a?.[row]?.[i] !== b?.[row]?.[i]) return false;
  }
  return true;
}

/**
 * Open a sorted, filterable view of an authored worksheet with formula entry enabled.
 * Ordering, filters and list selection are local. Each row ID is its one-based
 * worksheet row. Raw typed edits update that physical cell in workbook history.
 * Use display for formatted text. Copy returns displayed TSV for at most 10,000
 * visible cells and 1 MiB, subject to all presenter copy policies.
 *
 * Requires a local rectangle within the used sheet bounds with at most 100,000
 * records, 256 columns and one million cells including headers. Empty, mixed,
 * formula and error columns remain visible and read-only. Blank values sort last.
 * @throws Error on an invalid range, merge, duplicate or invalid header, untrusted
 * presenter or outstanding worksheet draft. Changing sheet, structure, headers,
 * field types or edit mode retires the view. Inspect getSnapshot().reason and
 * open a new list. Dispose before releasing the owning presenter.
 * @example
 * ```ts
 * const list = createWorksheetList(presenter, { range: "B2:F20", header: true });
 * list.filter({field:"Region",op:"equals",value:"East"});
 * list.sort("Qty");
 * const text = list.copy();
 * list.dispose();
 * ```
 */
export function createWorksheetList(
  presenter: WorkbookPresenter,
  { range, header }: WorksheetListOptions,
): FilterView {
  let state = presenter.getSnapshot();
  const session = formulaSession(presenter, state);
  const editor = session.entry.editor;
  const structure = editor.getStructureRevision();
  const { sheetId } = state;
  const firstSheet = visibleSheetById(state.book, sheetId);
  if (!firstSheet) throw Error("Unknown worksheet");
  let sheet = firstSheet;
  const name = sheet.name;
  const area = listArea(sheet, { range, header });
  let data = readList(state, sheet, area, header);
  const fields = data.fields;

  function check() {
    if (
      session.current() !== state ||
      editor.getWorkbook() !== state.book ||
      editor.getStructureRevision() !== structure
    )
      throw Error("Source changed. Open the list again.");
  }
  const list: FilterView = createFilterView({
    fields,
    retireOnError: true,
    closed: session.closed,
    subscribe: presenter.subscribe,
    read() {
      const next = session.current();
      if (
        next.sheetId !== sheetId ||
        next.mode !== "navigate" ||
        editor.getStructureRevision() !== structure
      )
        throw Error(
          "Sheet, structure or edit mode changed. Open the list again.",
        );
      if (next.book !== state.book) {
        const source = visibleSheetById(next.book, sheetId);
        if (!source || source.name !== name)
          throw Error("Worksheet changed. Open the list again.");
        const reuse =
          !data.calculated &&
          state.book.layout === next.book.layout &&
          sameCells(sheet, source, area);
        const updated = reuse ? data : readList(next, source, area, header);
        if (
          updated.labels.some((value, i) => value !== data.labels[i]) ||
          updated.fields.some(
            (f, i) =>
              f.type !== fields[i].type || f.blocked !== fields[i].blocked,
          )
        )
          throw Error("Column headers or types changed. Open the list again.");
        data = updated;
        sheet = source;
      }
      state = next;
      check();
      return data.records;
    },
    display(record, column) {
      check();
      return workbookValue(
        state,
        sheet,
        Number(record.id) - 1,
        area.column + column,
        display,
      ).text;
    },
    copy(ids, left, right) {
      check();
      return copySheetRows(
        presenter,
        state,
        sheet,
        ids,
        area.column + left,
        area.column + right,
        display,
      );
    },
    write(id, field, value) {
      check();
      const column = fields.findIndex((f) => f.field === field);
      const at = { sheetId, row: Number(id) - 1, column: area.column + column };
      // The projection has already parsed a typed literal. Bypass free-form entry
      // so formula-shaped text and fractional rates keep their exact values.
      if (
        column < 0 ||
        fields[column].blocked ||
        typeof readStoredCell(sheet, at) === "object"
      )
        throw Error("Read-only column");
      const before = state;
      const apply =
        readStoredCell(sheet, at) === ""
          ? entryPermission(editor, session.entry).writeLiteral
          : editor.apply;
      // A host validator can close this view or change display policy. Check
      // again after host callbacks and release the guard before the next write.
      const stop = editor.registerValidator((_, book) => {
        if (
          book === before.book &&
          (session.closed() ||
            presenter.getSnapshot() !== before ||
            list.getSnapshot().status !== "live")
        )
          throw Error("Source changed. Open the list again.");
        return [];
      });
      try {
        session.protect(() => apply(before.revision, [{ ...at, value }]));
      } finally {
        stop();
      }
    },
  });
  return list;
}
