import { createWorkbook, type Workbook } from "@dattum/core";
import type { XlsxDialect, XlsxImport } from "./index.js";
import { XlsxError } from "./job.js";

function invalid(): never {
  throw new XlsxError("invalid", "Invalid worksheet list or opening sheet.");
}

/** Read the metadata that structured clone can transfer, without invoking
 * a getter or trusting an inherited value. Absence is a valid default only
 * for optional fields. */
function field<T extends object, K extends keyof T>(
  input: T,
  key: K,
): T[K] | undefined {
  if (!input || typeof input !== "object") invalid();
  const property = Object.getOwnPropertyDescriptor(input, key);
  if (!property && !(key in input)) return;
  if (property?.enumerable && "value" in property) return property.value;
  throw new XlsxError(
    "unsupported",
    "Worksheet metadata must be transferable.",
  );
}

/** Capture file choices apart from the workbook. Hidden content still
 * requires both an explicit source and the opt-in below. */
export type ExportSettings = {
  source?: "new" | undefined;
  includeHiddenSheets?: boolean | undefined;
  includeSheetDimensions?: boolean | undefined;
};

export function booleanOption(
  options: Pick<
    ExportSettings,
    "includeHiddenSheets" | "includeSheetDimensions"
  >,
  key: "includeHiddenSheets" | "includeSheetDimensions",
) {
  const choice = field(options, key);
  if (choice === undefined) return false;
  if (typeof choice !== "boolean")
    throw new XlsxError("invalid", "Expected a boolean for " + key);
  return choice;
}

/** Capture own plain fields. Repeat after worker transfer. */
export function exportSettings(settings: ExportSettings) {
  const source = field(settings, "source");
  const includeHiddenSheets = booleanOption(settings, "includeHiddenSheets");
  const includeSheetDimensions = booleanOption(
    settings,
    "includeSheetDimensions",
  );
  if (source !== "new" && (source !== undefined || includeHiddenSheets))
    throw new XlsxError(
      "invalid",
      "Choose an explicit source for hidden worksheet export.",
    );
  return { source, includeHiddenSheets, includeSheetDimensions };
}

/** Validate physical positions and opening tab in both directions. Inspect
 * only the sheet directory. Core restores the worksheet contents separately. */
function worksheetRoster(
  book: Workbook,
  id: string | undefined,
  include: boolean,
) {
  const sheets = field(book, "sheets");
  const revision = field(book, "revision");
  if (
    !Array.isArray(sheets) ||
    sheets.length < 1 ||
    sheets.length > 128 ||
    typeof revision !== "number" ||
    !Number.isSafeInteger(revision) ||
    revision < 0
  )
    invalid();
  const entries = Array.from({ length: sheets.length }, (_, i) => {
    const sheet = field(sheets, i);
    if (!sheet) invalid();
    const id = field(sheet, "id"),
      name = field(sheet, "name"),
      visibility = field(sheet, "visibility");
    if (typeof name !== "string" || typeof id !== "string") invalid();
    if (!include && visibility !== undefined && visibility !== "visible")
      throw new XlsxError(
        "unsupported",
        "Hidden worksheets require explicit permission.",
      );
    return {
      id,
      name,
      visibility: visibility === undefined ? "visible" : visibility,
    };
  });
  // Reuse core identity and name validation without copying any cell data.
  try {
    createWorkbook(entries);
  } catch {
    invalid();
  }
  const hidden = entries.filter((s) => s.visibility === "hidden").length;
  const veryHidden = entries.filter(
    (s) => s.visibility === "veryHidden",
  ).length;
  // XLSX counts physical positions, including any leading hidden tabs.
  // Leave the entire view absent for an ordinary default export.
  const first =
    hidden || veryHidden
      ? entries.findIndex((sheet) => sheet.visibility === "visible")
      : undefined;
  const active =
    id === undefined ? first : entries.findIndex((sheet) => sheet.id === id);
  if (active !== undefined && entries[active]?.visibility !== "visible")
    invalid();
  return { entries, revision, first, active, hidden, veryHidden };
}

/** At the point of import the source counts must match the physical
 * states exactly. Later, Show changes those states but keeps the counts. */
export function checkImportRoster(
  { workbook: book, activeSheetId: id, pivot }: XlsxImport,
  include: boolean,
) {
  const { entries, hidden, veryHidden } = worksheetRoster(book, id, include);
  // Match the source and report requirements of the pivot reader. Hidden
  // sheets may coexist with a report but cannot be either endpoint.
  if (pivot !== undefined) {
    const visible = (id: string) =>
      entries.some((s) => s.id === id && s.visibility === "visible");
    if (
      !pivot ||
      typeof pivot.range !== "string" ||
      !pivot.range ||
      !visible(pivot.sheetId) ||
      !visible(pivot.sourceSheetId) ||
      pivot.sheetId === pivot.sourceSheetId
    )
      throw new XlsxError(
        "invalid",
        "Invalid PivotTable source or report worksheet.",
      );
  }
  const marker = field(book, "sourceHiddenSheets");
  if (hidden || veryHidden) {
    if (
      !marker ||
      field(marker, "hidden") !== hidden ||
      field(marker, "veryHidden") !== veryHidden
    )
      invalid();
  } else if (marker !== undefined) invalid();
}

/** Capture a value independent of the sheets before structured cloning.
 * Recompute it in the worker and after any sheet replacement. Worksheet
 * IDs are local to the workbook and need not equal part numbers. */
export function exportRoster(
  book: Workbook,
  id: string | undefined,
  target: {
    mode: "data-only" | "formatted";
    dialect: XlsxDialect;
    pivot: unknown;
    review: boolean;
  },
  settings: ReturnType<typeof exportSettings>,
) {
  const sourceHiddenSheets = field(book, "sourceHiddenSheets");
  if (sourceHiddenSheets !== undefined)
    throw new XlsxError(
      "unsupported",
      "Cannot copy a workbook opened with hidden worksheets.",
    );
  const { entries, revision, first, active } = worksheetRoster(
    book,
    id,
    settings.includeHiddenSheets,
  );
  if (first !== undefined && target.pivot !== undefined)
    throw new XlsxError(
      "unsupported",
      "PivotTable export requires every worksheet to be visible.",
    );
  // JSON keeps the manifest by value even if a host reuses mutable arrays.
  // A null marker denotes the only admissible source, with no hidden original.
  const manifest = JSON.stringify({
    revision,
    settings,
    review: target.review,
    mode: target.mode,
    dialect: target.dialect,
    id,
    active,
    sourceHiddenSheets: null,
    sheets: entries,
  });
  return { active, first, manifest };
}

export function checkRoster(actual: string, expected: unknown) {
  if (actual !== expected)
    throw new XlsxError(
      "invalid",
      "Worksheet list or file settings changed during export.",
    );
}
