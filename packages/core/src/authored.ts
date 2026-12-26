import { numberFormatAt } from "./styles.js";
import { entryText, parseEntryText } from "./entry-text.js";
import type { Cell } from "./index.js";
import { previewFields, type PasteRequest } from "./paste.js";
import type { TransactionPreview, Transactions } from "./proposals.js";
import {
  workbookEditor,
  type CellWrite,
  type EntryActions,
  type WorkbookEditor,
} from "./transactions.js";
import { readStoredCell, type Workbook } from "./workbook.js";

// Do not accept a structurally compatible copy whose methods still close
// over another document. Only this module creates and binds entry handles.
const owners = new WeakMap<WorkbookEntry, WorkbookEditor>();
export function ownsEntry(editor: WorkbookEditor, entry: WorkbookEntry) {
  return owners.get(entry) === editor;
}

/** A separate, non-serializable capability for a newly authored workbook.
 * Ordinary editor writes and agent proposals keep their type constraints.
 * Formula and error cells remain protected. Paste cannot create formulas.
 */
export interface WorkbookEntry extends Pick<
  Transactions,
  "commit" | "cancelPreview"
> {
  /** The only editor this capability can update. */
  readonly editor: WorkbookEditor;
  /** Render the raw value for editing, escaping literal strings when necessary. */
  serialize(value: CellWrite["value"]): string;
  /** Commit free-form text at the given revision. An empty field clears the cell. */
  apply(
    baseRevision: number,
    at: Cell & { sheetId: string },
    text: string,
  ): number;
  /** Infer scalar fields and preview one atomic edit. Commit or cancel on this capability. */
  previewPaste(request: PasteRequest): TransactionPreview;
}

/**
 * Create a local editor and a separate typed entry capability for a trusted new workbook.
 * Pass the capability only to views that may change the type of a free-form cell.
 * Existing imports and replicas should keep their original editors and entry rules.
 * @example
 * ```ts
 * const { editor, entry } = createAuthoredWorkbook({ source: "new", workbook });
 * const p = createWorkbookPresenter(editor, { entry });
 * p.draft("0.125");
 * p.commit();
 * p.dispose();
 * ```
 */
export function createAuthoredWorkbook({
  source,
  workbook,
}: {
  source: "new";
  workbook: Workbook;
}) {
  if (source !== "new")
    throw Error("Typed entry requires an authored workbook");
  let access!: EntryActions;
  const editor = workbookEditor(workbook, (writer) => {
    access = writer;
  });
  const entry: WorkbookEntry = {
    editor,
    serialize: entryText,
    apply(base, { sheetId, row, column }, text) {
      const sheet = editor.getWorkbook().sheets.find((s) => s.id === sheetId);
      if (!sheet) throw Error("Unknown sheet");
      const previous = readStoredCell(sheet, { row, column });
      if (typeof previous === "object") throw Error("Read-only cell");
      const percent = numberFormatAt(editor.getWorkbook(), {
        sheetId,
        row,
        column,
      }).endsWith("%");
      const value = percent
        ? percentageInput(text, previous)
        : parseEntryText(text, previous);
      return access.apply(base, [{ sheetId, row, column, value }]);
    },
    previewPaste(request) {
      return previewFields(
        editor,
        request,
        (_previous, text) => parseEntryText(text),
        access.preview,
      );
    },
    commit: access.commit,
    cancelPreview: access.cancelPreview,
  };
  owners.set(entry, editor);
  return Object.freeze({ editor, entry: Object.freeze(entry) });
}

// Formatting an existing value changes only its display. The convenience
// conversion applies to direct entry into an empty percent cell. Editing a
// populated cell starts from the raw number. An explicit % always scales.
function percentageInput(text: string, previous: CellWrite["value"]) {
  const value = parseEntryText(text, previous);
  if (text.startsWith("'")) return value;
  const explicit = text.endsWith("%");
  const input = explicit ? parseEntryText(text.slice(0, -1)) : value;
  if (
    typeof input !== "number" ||
    (!explicit && (previous !== undefined || Math.abs(input) < 1))
  )
    return value;
  const fraction = input / 100;
  if (input !== 0 && Math.abs(fraction) < 2 ** -1022) return value;
  // Direct input is limited to 15 significant digits. Avoid introducing a
  // sixteenth digit when dividing a decimal like 12.3 by a hundred.
  return Number(fraction.toPrecision(15));
}
