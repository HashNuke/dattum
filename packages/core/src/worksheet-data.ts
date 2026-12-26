import { formulaSession } from "./formula-session.js";
import { address, type WorkbookPresenter } from "./index.js";
import { intersects } from "./layout.js";
import { listArea } from "./worksheet-list.js";
import { readStoredCell, type Worksheet } from "./workbook.js";
import type { WorksheetWindow } from "./worksheet.js";

type State = ReturnType<WorkbookPresenter["getSnapshot"]>;
const changed = "Worksheet changed. Review the range again.";

export function regionAddress(area: WorksheetWindow) {
  return (
    address(area) +
    ":" +
    address({
      row: area.row + area.rows - 1,
      column: area.column + area.columns - 1,
    })
  );
}

/** Share the authenticated session and live calculation with table and pivot tools.
 * Controllers own no additional editor or calculation. Closing either end expires
 * all previews, even when a host closes one from a synchronous validator. */
export function worksheetData(p: WorkbookPresenter) {
  const session = formulaSession(p, p.getSnapshot());
  const editor = session.entry.editor;
  let closed = false;
  function current(expected?: State) {
    if (closed || session.closed()) throw Error("Worksheet tool closed");
    const state = session.current();
    if (
      state.mode !== "navigate" ||
      (expected && state !== expected) ||
      editor.getWorkbook() !== state.book
    )
      throw Error(changed);
    return state;
  }
  function bind() {
    const state = current();
    const sheet = state.book.sheets.find((s) => s.id === state.sheetId)!;
    return { state, sheet };
  }
  return {
    current,
    bind,
    editor,
    closed: () => closed || session.closed(),
    visit: session.visit,
    commit(before: State, write: () => number) {
      current(before);
      const stop = editor.registerValidator((_, book) => {
        if (
          book === before.book &&
          (closed || session.closed() || p.getSnapshot() !== before)
        )
          throw Error(changed);
        return [];
      });
      try {
        let revision: number | undefined;
        session.protect(() => {
          revision = write();
        });
        return revision!;
      } finally {
        stop();
      }
    },
    select(before: State, area: WorksheetWindow) {
      current(before);
      const visit = session.visit();
      p.select({ row: area.row, column: area.column });
      // Selection callbacks can switch documents or begin an unrelated edit.
      const state = current();
      if (
        session.visit() !== visit ||
        state.format.locale !== before.format.locale ||
        state.book !== before.book ||
        state.sheetId !== before.sheetId ||
        state.selection.row !== area.row ||
        state.selection.column !== area.column ||
        state.band.count !== 1
      )
        throw Error(changed);
      if (area.rows > 1 || area.columns > 1)
        p.extend({
          row: area.row + area.rows - 1,
          column: area.column + area.columns - 1,
        });
      const selected = current();
      if (
        session.visit() !== visit ||
        selected.format.locale !== before.format.locale ||
        selected.book !== before.book ||
        selected.sheetId !== before.sheetId ||
        selected.selection.row !== area.row ||
        selected.selection.column !== area.column ||
        selected.extent.row !== area.row + area.rows - 1 ||
        selected.extent.column !== area.column + area.columns - 1 ||
        selected.band.count !== area.rows * area.columns
      )
        throw Error(changed);
    },
    dispose() {
      closed = true;
    },
  };
}

/** A range source must have unambiguous, portable literal labels.
 * Tables and pivot inputs use this stricter rule even for a temporary report. */
export function worksheetRegion(state: State, sheet: Worksheet, range: string) {
  const area = listArea(sheet, { range, header: true });
  if (
    state.book.layout?.some(
      (m) =>
        m.kind === "merge" && m.sheetId === sheet.id && intersects(m, area),
    )
  )
    throw Error("The range includes merged cells. Unmerge them first.");
  const seen = new Set<string>();
  const labels = Array.from({ length: area.columns }, (_, i) => {
    const at = { row: area.row, column: area.column + i };
    const value = readStoredCell(sheet, at);
    if (
      typeof value !== "string" ||
      !value ||
      value !== value.trim() ||
      value.length > 128 ||
      Array.from(value).some((ch) => ch.charCodeAt(0) < 32) ||
      /[\ud800-\udfff\ufffe\uffff]/u.test(value) ||
      /[[\]#@']|_x[\da-f]{4}_/i.test(value)
    )
      throw Error("Use a plain text header in " + address(at) + ".");
    const key = value.toUpperCase();
    if (seen.has(key)) throw Error("Duplicate header in " + address(at) + ".");
    seen.add(key);
    return value;
  });
  return { area, labels: Object.freeze(labels) };
}
