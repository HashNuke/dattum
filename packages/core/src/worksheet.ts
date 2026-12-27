import { conditionalStyle } from "./conditions.js";
import { mergeAt, intersects } from "./layout.js";
import { appearanceAt } from "./appearance.js";
import { numericText } from "./styles.js";
import { address, columnName, type Cell } from "./index.js";
import {
  visibleSheetById,
  readStoredCell,
  type Scalar,
  type StoredValue,
  type Workbook,
} from "./workbook.js";

/** Zero-based visible origin and requested size. At most 10,000 cells per projection. */
export type WorksheetWindow = Cell &
  Readonly<{ rows: number; columns: number }>;

function display(value?: Scalar) {
  if (value === undefined) return "";
  if (typeof value === "object") return value.error;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}
export function describe(value?: StoredValue) {
  const base = { source: "", cached: false };
  if (value === undefined) return { ...base, kind: "blank", text: "" };
  if (typeof value === "object" && "formula" in value)
    return {
      kind: "formula",
      source: "=" + value.formula,
      cached: value.cached !== undefined,
      text:
        value.cached === undefined
          ? "=" + value.formula
          : display(value.cached),
    };
  return {
    ...base,
    kind:
      typeof value === "object"
        ? "error"
        : typeof value === "string"
          ? "text"
          : typeof value,
    text: display(value),
  };
}

// Copy and grid rendering use the same calculation, cache freshness and
// formatter path. Only the worksheet may show an unverified formula with
// no cached value. Copying its source requires a separate authorized action.
export function displayCell(
  book: Workbook,
  at: Cell & { sheetId: string },
  value: StoredValue | undefined,
  format?: import("./formatters.js").FormatText,
  calculated?: import("./calculation.js").Calculation["read"],
  revealSource = false,
) {
  const formula = typeof value === "object" && "formula" in value;
  const cached = formula && !calculated;
  const result = formula ? (calculated ? calculated(at) : value.cached) : value;
  const stale =
    cached &&
    (book.contentRevision ?? book.revision) > 0 &&
    typeof result === "number";
  const raw = stale ? undefined : result;
  const fallback = stale
    ? "Stale"
    : cached && raw === undefined && revealSource
      ? "=" + value.formula
      : numericText(book, at, raw, display(raw), format?.locale);
  return { value: result, text: format ? format(at, raw, fallback) : fallback };
}

/**
 * Present a bounded worksheet window independently of the selected cell.
 * Selection may be off screen. Cached formula results are unverified.
 * @param calculated - Optional live formula reader for the same trusted revision. The inspector retains stored metadata.
 * @param showFormulas - Show stored source in the grid for a trusted source view.
 * @throws RangeError for a hidden or unknown sheet, invalid position or oversized request.
 */
export function projectWorksheet(
  book: Workbook,
  sheetId: string,
  selection: Cell,
  window: WorksheetWindow,
  format?: import("./formatters.js").FormatText,
  calculated?: import("./calculation.js").Calculation["read"],
  showFormulas = false,
) {
  const sheet = visibleSheetById(book, sheetId);
  if (!sheet) throw new RangeError("Unknown worksheet");
  if (
    ![window.rows, window.columns].every((n) => Number.isInteger(n) && n > 0) ||
    window.rows * window.columns > 10000
  )
    throw new RangeError("Invalid worksheet window");
  readStoredCell(sheet, window);
  const inspector = {
    address: address(selection),
    ...describe(readStoredCell(sheet, selection)),
  };
  const headers = Array.from(
    { length: Math.min(window.columns, 16384 - window.column) },
    (_, i) => columnName(window.column + i),
  );
  const rows = Array.from(
    { length: Math.min(window.rows, 1048576 - window.row) },
    (_, i) => {
      const row = window.row + i;
      return {
        row,
        cells: headers.map((_, j) => {
          const column = window.column + j;
          const m = mergeAt(book, { sheetId, row, column });
          const at = m
            ? { sheetId, row: m.row, column: m.column }
            : { sheetId, row, column };
          const covered =
            !!m &&
            (row !== Math.max(window.row, m.row) ||
              column !== Math.max(window.column, m.column));
          const span =
            m && !covered
              ? {
                  rows:
                    Math.min(m.row + m.rows, window.row + window.rows) - row,
                  columns:
                    Math.min(
                      m.column + m.columns,
                      window.column + window.columns,
                    ) - column,
                }
              : undefined;
          const value = covered ? undefined : readStoredCell(sheet, at);
          const formula = typeof value === "object" && "formula" in value;
          return {
            row,
            column,
            ...(m ? { covered, span } : {}),
            ...(book.formats?.length || book.conditions?.length
              ? {
                  appearance: book.conditions?.length
                    ? conditionalStyle(book, at).appearance
                    : appearanceAt(book, at),
                }
              : {}),
            selected: row === selection.row && column === selection.column,
            text: covered
              ? ""
              : showFormulas && formula
                ? "=" + value.formula
                : displayCell(book, at, value, format, calculated, true).text,
          };
        }),
      };
    },
  );
  return { name: sheet.name, inspector, headers, rows };
}

/** Projected headers, display cells and selected cell details for one view. */
export type WorksheetView = ReturnType<typeof projectWorksheet>;

/** An explicit data rectangle. A header consumes the first row and stays fixed. */
export type WorksheetArea = WorksheetWindow & Readonly<{ header: boolean }>;
/** A zero-based source column within the area and its requested view direction. */
export type WorksheetOrder = Readonly<{ column: number; descending: boolean }>;

/**
 * Project a sortable worksheet rectangle with original addresses for editing.
 * Pass cells back to presenter.select. Never use a display rank for a write.
 * Omit order to reset. Blanks stay last and ties follow source order. Mixed
 * types, formulas and errors disable the affected key. Source cells, caches,
 * selection and history are untouched. Limited to 10,000 projected cells.
 * @throws RangeError for a hidden or unknown sheet, clipped rectangle, invalid header or out-of-area key.
 */
export function projectWorksheetOrder(
  state: ReturnType<
    import("./workbook-presenter.js").WorkbookPresenter["getSnapshot"]
  >,
  area: WorksheetArea,
  order?: WorksheetOrder,
) {
  const sheet = visibleSheetById(state.book, state.sheetId);
  if (!sheet) throw new RangeError("Unknown worksheet");
  if (
    typeof area.header !== "boolean" ||
    area.rows <= Number(area.header) ||
    area.column + area.columns > 16384 ||
    area.row + area.rows > 1048576 ||
    (order &&
      (!Number.isInteger(order.column) ||
        order.column < area.column ||
        order.column >= area.column + area.columns ||
        typeof order.descending !== "boolean"))
  )
    throw RangeError("Invalid worksheet order");
  if (
    order &&
    state.book.layout?.some(
      (m) =>
        m.kind === "merge" &&
        m.sheetId === state.sheetId &&
        intersects(m, area),
    )
  )
    throw Error("Cannot order merged cells");
  const view = projectWorksheet(
    state.book,
    state.sheetId,
    state.selection,
    area,
    state.format,
    state.calculated,
    state.showFormulas,
  );
  const body = view.rows.slice(Number(area.header));
  const rows = body.map((r) => ({
    ...r,
    cells: r.cells.map((c) => ({
      ...c,
      selected: state.band.edges(c) !== undefined,
    })),
  }));
  const headers = view.headers.map((letter, i) => {
    const column = area.column + i;
    const values = body.map((r) =>
      readStoredCell(sheet, { row: r.row, column }),
    );
    const types = new Set(
      values.filter((v) => v !== undefined).map((v) => typeof v),
    );
    const disabled = types.has("object")
      ? "Cannot order by formula caches or errors"
      : types.size > 1
        ? "Mixed column types"
        : !types.size
          ? "Empty column"
          : undefined;
    const title = area.header ? view.rows[0].cells[i].text || letter : letter;
    return { column, title, disabled };
  });
  const reason = order
    ? headers[order.column - area.column].disabled
    : undefined;
  if (order && !reason) {
    const keys = new Map(
      rows.map((r) => [
        r.row,
        readStoredCell(sheet, { row: r.row, column: order.column }),
      ]),
    );
    rows.sort((a, b) => {
      const x = keys.get(a.row),
        y = keys.get(b.row);
      if (x === undefined || y === undefined)
        return Number(x === undefined) - Number(y === undefined);
      const cmp =
        typeof x === "string"
          ? x.localeCompare(String(y))
          : Number(x) - Number(y);
      return order.descending ? -cmp : cmp;
    });
  }
  return { rows, headers, reason, order: reason ? undefined : order };
}
