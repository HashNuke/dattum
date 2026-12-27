import {
  sheetCreation,
  sheetObservers,
  type SheetCreation,
} from "./sheet-creation.js";
import {
  visibilityActions,
  type SheetVisibilityActions,
} from "./sheet-visibility.js";
import { prepareEntrySession } from "./formula-session.js";
import { createCalculation, type Calculation } from "./calculation.js";
import { parseFormula } from "@dattum/formulas";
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
import { readStoredCell, type StoredValue, type Workbook } from "./workbook.js";

// Do not accept a structurally compatible copy whose methods still close
// over another document. Only this module creates and binds entry handles.
type Permission = {
  editor: WorkbookEditor;
  references: EntryActions["references"];
  present: typeof prepareEntrySession;
  writeLiteral: EntryActions["apply"];
  formulas?: {
    entry: FormulaEntry;
    calculate: () => Calculation;
    replace: EntryActions["replace"];
  };
};
const owners = new WeakMap<WorkbookEntry, Permission>();
export function entryPermission(editor: WorkbookEditor, entry: WorkbookEntry) {
  const grant = owners.get(entry);
  if (grant?.editor !== editor)
    throw Error("Entry belongs to a different editor");
  return grant;
}

/** A separate, non-serializable capability for a newly authored workbook.
 * Ordinary editor writes and agent proposals keep their type constraints.
 * Only FormulaEntry may replace uncached formulas. Paste never creates formulas.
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

/** Local source-editing capability. Direct scalar entry can replace a formula.
 * Neither typed clipboard previews nor ordinary editor writes get this permission. */
export interface FormulaEntry extends WorkbookEntry {
  /** Apply supported source without its leading equals sign or a cached value.
   * @throws Error on invalid source, a stale revision or a protected target. */
  applyFormula(
    baseRevision: number,
    at: Cell & { sheetId: string },
    source: string,
  ): number;
}
type NewBook = {
  source: "new";
  workbook: Workbook;
  sheets?: boolean;
  visibility?: boolean;
};
type Authored<E extends WorkbookEntry> = Readonly<{
  editor: WorkbookEditor;
  entry: E;
  sheets?: SheetCreation;
  visibility?: SheetVisibilityActions;
}>;
type WithSheets = Readonly<{ sheets: SheetCreation }>;
type WithVisibility = Readonly<{
  visibility: Required<SheetVisibilityActions>;
}>;
/** Enable independent sheet creation, visibility and trusted formula entry in the same workbook. */
export function createAuthoredWorkbook(
  options: NewBook & { sheets: true; visibility: true; formulas: true },
): Authored<FormulaEntry> & WithSheets & WithVisibility;
/** Enable both roster capabilities. Direct formula edits remain a separate opt-in. */
export function createAuthoredWorkbook(
  options: NewBook & { sheets: true; visibility: true; formulas?: boolean },
): Authored<WorkbookEntry> & WithSheets & WithVisibility;
/** Enable sheet visibility and trusted formulas without requiring the Add Sheet capability. */
export function createAuthoredWorkbook(
  options: NewBook & { visibility: true; formulas: true },
): Authored<FormulaEntry> & WithVisibility;
/**
 * Opt into Hide and Show for a new workbook. Omitting visibility keeps these actions
 * unavailable. Supply the returned capability only to views that may change the roster.
 * Hidden worksheets are retained in the data and may still be read by the host.
 * @throws Error if the workbook carries hidden worksheet counts from an import.
 * @example
 * ```ts
 * const {editor, visibility} = createAuthoredWorkbook({ source: "new", workbook, visibility: true });
 * const state = visibility.getSnapshot();
 * if (state.canHide) visibility.hide(state.revision, activeSheetId);
 * ```
 */
export function createAuthoredWorkbook(
  options: NewBook & { visibility: true; formulas?: boolean },
): Authored<WorkbookEntry> & WithVisibility;
/** Create a trusted workbook with independent sheet creation and formula entry capabilities. */
export function createAuthoredWorkbook(
  options: NewBook & { sheets: true; formulas: true },
): Authored<FormulaEntry> & WithSheets;
/** Enable a separate sheet-creation capability. Omit sheets to disable sheet creation.
 * @example
 * ```ts
 * const {editor,sheets}=createAuthoredWorkbook({source:"new",workbook,sheets:true});
 * const receipt=sheets.add(editor.getChangeRevision());
 * ```
 */
export function createAuthoredWorkbook(
  options: NewBook & { sheets: true; formulas?: boolean },
): Authored<WorkbookEntry> & WithSheets;
/**
 * Enable trusted direct formula edits for a new workbook. Each presenter
 * receiving this entry owns and disposes its own local calculation. Omit
 * the separate calculate option. Keep this capability out of imports or replicas.
 * @example
 * ```ts
 * const {editor, entry}=createAuthoredWorkbook({source:"new", workbook, formulas:true});
 * const view=createWorkbookPresenter(editor,{entry});
 * view.select({ row: 2, column: 0 });
 * view.draft("=SUM(A1:A2)", "formula");
 * view.commit();
 * view.dispose();
 * ```
 */
export function createAuthoredWorkbook(
  options: NewBook & { formulas: true },
): Authored<FormulaEntry>;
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
export function createAuthoredWorkbook(
  options: NewBook & { formulas?: boolean },
): Authored<WorkbookEntry>;
export function createAuthoredWorkbook({
  source,
  workbook,
  formulas = false,
  sheets = false,
  visibility = false,
}: NewBook & { formulas?: boolean }): Authored<WorkbookEntry> {
  if (typeof visibility !== "boolean")
    throw Error("Expected a Boolean visibility option");
  if (typeof sheets !== "boolean")
    throw Error("Expected a Boolean sheets option");
  if (typeof formulas !== "boolean")
    throw Error("Expected a Boolean formulas option");
  if (source !== "new")
    throw Error("Typed entry requires an authored workbook");
  const observers = sheets || visibility ? sheetObservers() : undefined;
  let access!: EntryActions;
  const editor = workbookEditor(
    workbook,
    (references, proposals, prepare, publish) => {
      access = {
        references,
        appendSheet: (base, sheet) =>
          publish(
            prepare(
              base,
              [],
              "history",
              undefined,
              undefined,
              undefined,
              undefined,
              sheet,
            ),
            "apply",
          ),
        ...proposals("entry"),
        replace: (base, writes) =>
          publish(prepare(base, writes, "formula-entry"), "formula-entry"),
        apply: (base, writes) =>
          publish(prepare(base, writes, "entry"), "entry"),
      };
    },
    observers,
  );
  // Check the owned snapshot after input getters and cloning. Even a source
  // with every sheet restored retains its original import restrictions.
  if (visibility && editor.getWorkbook().sourceHiddenSheets)
    throw Error(
      "Imported workbooks cannot receive authored visibility actions.",
    );
  const grant = {
    ...(sheets && {
      sheets: sheetCreation(editor, access.appendSheet, observers!),
    }),
    ...(visibility && {
      visibility: visibilityActions(
        editor,
        access.appendSheet,
        observers!,
        "author",
      ),
    }),
  };
  const entry: WorkbookEntry = {
    editor,
    serialize: entryText,
    apply(base, { sheetId, row, column }, text) {
      const sheet = editor.getWorkbook().sheets.find((s) => s.id === sheetId);
      if (!sheet) throw Error("Unknown sheet");
      const previous = readStoredCell(sheet, { row, column });
      const replacing = typeof previous === "object";
      if (replacing && (!formulas || !("formula" in previous)))
        throw Error("Read-only cell");
      const at = { sheetId, row, column };
      const value = numberFormatAt(editor.getWorkbook(), at).endsWith("%")
        ? percentageInput(text, previous)
        : parseEntryText(text, replacing ? undefined : previous);
      const write = { ...at, value };
      return replacing
        ? access.replace(base, [write])
        : access.apply(base, [write]);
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
  if (formulas) {
    const authorized: FormulaEntry = Object.freeze({
      ...entry,
      applyFormula(
        base: number,
        { sheetId, row, column }: Cell & { sheetId: string },
        source: string,
      ) {
        if (typeof source !== "string") throw Error("Expected formula source");
        const issue = parseFormula(source).problem;
        if (issue)
          throw Error(
            issue === "limit"
              ? "Formula exceeds local limits"
              : issue === "syntax"
                ? "Invalid formula syntax"
                : "Unsupported formula",
          );
        return access.replace(base, [
          {
            sheetId,
            row,
            column,
            value: Object.freeze({ formula: source }),
          },
        ]);
      },
    });
    owners.set(authorized, {
      editor,
      references: access.references,
      present: prepareEntrySession,
      writeLiteral: access.apply,
      formulas: {
        entry: authorized,
        replace: access.replace,
        calculate: () => createCalculation(editor),
      },
    });
    return Object.freeze({ editor, ...grant, entry: authorized });
  }
  owners.set(entry, {
    editor,
    references: access.references,
    present: prepareEntrySession,
    writeLiteral: access.apply,
  });
  return Object.freeze({ editor, ...grant, entry: Object.freeze(entry) });
}

// Formatting an existing value changes only its display. The convenience
// conversion applies to direct entry into an empty percent cell. Editing a
// populated cell starts from the raw number. An explicit % always scales.
function percentageInput(text: string, previous: StoredValue | undefined) {
  const value = parseEntryText(
    text,
    typeof previous === "object" ? undefined : previous,
  );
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
