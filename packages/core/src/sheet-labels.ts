import { visibleSheets } from "./workbook.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

export function normalizeSheetName(name: string) {
  return name.trim().replace(/\s+/gu, " ").toUpperCase();
}

type SheetName = Readonly<{ id: string; name: string }>;

/** Keep tabs and source addresses distinguishable when an accessible name
 * collapses repeated whitespace. Use the same one-based position in both.
 * Invoke the result with a sheet from this list, optionally with an A1 address.
 * @example
 * const sheets = visibleSheets(snapshot.book);
 * const label = sheetLabels(sheets);
 * const reference = label(sheets[0], "B3");
 */
export function sheetLabels(sheets: readonly SheetName[]) {
  const names = sheets.map((s) => normalizeSheetName(s.name));
  const positions =
    new Set(names).size === names.length
      ? undefined
      : new Map(sheets.map((s, i) => [s.id, i + 1]));
  return ({ id, name }: SheetName, range?: string) => {
    const prefix = positions ? positions.get(id) + " · " : "";
    if (!range) return prefix + name;
    const label = /^[a-z_][a-z0-9_]*$/i.test(name)
      ? name
      : "'" + name.replaceAll("'", "''") + "'";
    return prefix + label + "!" + range;
  };
}

/** Project visible worksheet buttons or filter the picker by a case-insensitive name
 * fragment. Whitespace is folded for matching. Labels retain literal spelling
 * and use the visible order to disambiguate visually similar sheet names.
 * Use the stable ID for activation after checking for a live navigation state.
 *
 * @example
 * const matches = worksheetTabs(presenter.getSnapshot(), "sales");
 * const current = matches.find(tab => tab.selected);
 */
export function worksheetTabs(
  snapshot: ReturnType<WorkbookPresenter["getSnapshot"]>,
  query = "",
) {
  const sheets = visibleSheets(snapshot.book);
  const label = sheetLabels(sheets);
  const search = normalizeSheetName(query);
  return sheets
    .filter(
      (sheet) => !search || normalizeSheetName(sheet.name).includes(search),
    )
    .map((sheet) => ({
      id: sheet.id,
      label: label(sheet),
      selected: sheet.id === snapshot.sheetId,
    }));
}
