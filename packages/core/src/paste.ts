import { intersects } from "./layout.js";
import type { Cell } from "./index.js";
import type { TransactionPreview, TransactionRequest } from "./proposals.js";
import { parseCellEdit, type WorkbookEditor } from "./transactions.js";
import { readStoredCell } from "./workbook.js";

/** A plain TSV paste with inclusive zero-based endpoints. A single cell permits expansion. */
export type PasteRequest = Readonly<{
  sheetId: string;
  anchor: Cell;
  extent: Cell;
  text: string;
  transactionId: string;
}>;

/** Order either direction of a rectangular selection, including both endpoints. */
export function rectangle(a: Cell, b: Cell) {
  return Object.freeze({
    row: Math.min(a.row, b.row),
    column: Math.min(a.column, b.column),
    rows: Math.abs(a.row - b.row) + 1,
    columns: Math.abs(a.column - b.column) + 1,
  });
}
const limit = 1024 * 1024;
export function measure(source: string) {
  if (typeof source !== "string" || source.length > limit)
    throw Error("Paste up to 1 MiB of text");
  let bytes = 0;
  for (const ch of source) {
    const n = ch.codePointAt(0)!;
    bytes += n < 128 ? 1 : n < 2048 ? 2 : n < 65536 ? 3 : 4;
    if (bytes > limit) throw Error("Paste up to 1 MiB of text");
  }
  const text = source.replaceAll("\r\n", "\n").replace(/\n$/, "");
  if (text.includes("\r")) throw Error("Use LF or CRLF line breaks");
  // Count separators before splitting so a megabyte of tabs cannot allocate a million fields.
  let rows = 1,
    columns = 0,
    width = 1,
    cells = 1;
  for (const ch of text) {
    if (ch !== "\t" && ch !== "\n") continue;
    if (++cells > 10000) throw Error("Paste at most 10000 cells");
    if (ch === "\t") {
      width++;
      continue;
    }
    if (columns && columns !== width)
      throw Error("Paste a rectangular selection");
    columns = width;
    rows++;
    width = 1;
  }
  if (columns && columns !== width)
    throw Error("Paste a rectangular selection");
  return { text, rows, columns: width };
}
/**
 * Preview a plain TSV edit without changing the document. Quotes and equals signs are literal.
 * Empty fields clear cells. Existing numbers and Booleans require valid typed text.
 * Limit input to 1 MiB of UTF-8 and 10,000 cells. Commit or cancel the returned handle.
 */
export function previewPaste(
  editor: WorkbookEditor,
  request: PasteRequest,
): TransactionPreview {
  return previewFields(editor, request, parseCellEdit, (req) =>
    editor.preview(req),
  );
}

/** Shared TSV bounds and literal-field loop. Only the authored host can supply its private writer. */
export function previewFields(
  editor: WorkbookEditor,
  { sheetId, anchor, extent, text, transactionId }: PasteRequest,
  parse: typeof parseCellEdit,
  preview: WorkbookEditor["preview"],
): TransactionPreview {
  let operationIndex: number | undefined;
  try {
    const book = editor.getWorkbook();
    const sheet = book.sheets.find((s) => s.id === sheetId);
    if (!sheet) throw Error("Unknown sheet");
    readStoredCell(sheet, anchor);
    readStoredCell(sheet, extent);
    const area = rectangle(anchor, extent);
    const shape = measure(text);
    if (
      book.layout?.some(
        (m) =>
          m.kind === "merge" &&
          m.sheetId === sheetId &&
          intersects(m, { ...area, rows: shape.rows, columns: shape.columns }),
      )
    )
      throw Error("Cannot paste across merged cells");
    if (
      (area.rows !== 1 || area.columns !== 1) &&
      (shape.rows !== area.rows || shape.columns !== area.columns)
    )
      throw Error("Paste must match the selected rectangle");
    readStoredCell(sheet, {
      row: area.row + shape.rows - 1,
      column: area.column + shape.columns - 1,
    });
    const operations: TransactionRequest["operations"][number][] = [];
    for (const [i, line] of shape.text.split("\n").entries()) {
      for (const [j, field] of line.split("\t").entries()) {
        operationIndex = operations.length;
        const row = area.row + i,
          column = area.column + j;
        const expected = readStoredCell(sheet, { row, column });
        if (typeof expected === "object")
          throw Error("Formula and error cells are read-only");
        operations.push({
          kind: "setCell",
          row,
          column,
          sheetId,
          expected,
          value: parse(expected, field),
        });
      }
    }
    return preview({
      version: 1,
      transactionId,
      baseRevision: book.revision,
      operations,
    });
  } catch (e) {
    return {
      ok: false,
      error: {
        operationIndex,
        field: operationIndex === undefined ? "range" : "value",
        code: "paste",
        message: e instanceof Error ? e.message : "Paste failed",
      },
    };
  }
}
