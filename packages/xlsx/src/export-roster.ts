import { createWorkbook, type Workbook } from "@dattum/core";
import type { XlsxDialect } from "./index.js";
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

/** Both fields are required for new files that include hidden content. */
export type ExportAccess = {
  source?: "new" | undefined;
  includeHiddenSheets?: boolean | undefined;
};

/** Capture permission from own plain fields. Repeat after worker transfer. */
export function exportAccess(access: ExportAccess) {
  const source = field(access, "source");
  const choice = field(access, "includeHiddenSheets");
  const includeHiddenSheets = choice === undefined ? false : choice;
  if (
    (source !== undefined && source !== "new") ||
    typeof includeHiddenSheets !== "boolean" ||
    (includeHiddenSheets && source !== "new")
  )
    throw new XlsxError(
      "invalid",
      "Choose an explicit source for hidden worksheet export.",
    );
  return { source, includeHiddenSheets };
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
  access: ExportAccess = {},
) {
  const { source, includeHiddenSheets: include } = exportAccess(access);
  const sourceHiddenSheets = field(book, "sourceHiddenSheets");
  if (sourceHiddenSheets !== undefined)
    throw new XlsxError(
      "unsupported",
      "Cannot copy a workbook opened with hidden worksheets.",
    );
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
        "Cannot save hidden worksheets in a new file.",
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
  // XLSX counts physical positions, including any leading hidden tabs.
  // Leave the entire view absent for an ordinary default export.
  const hidden = entries.some((sheet) => sheet.visibility !== "visible");
  if (hidden && target.pivot !== undefined)
    throw new XlsxError(
      "unsupported",
      "PivotTable export requires every worksheet to be visible.",
    );
  const first = hidden
    ? entries.findIndex((sheet) => sheet.visibility === "visible")
    : undefined;
  const active =
    id === undefined ? first : entries.findIndex((sheet) => sheet.id === id);
  if (active !== undefined && entries[active]?.visibility !== "visible")
    invalid();
  // JSON keeps the manifest by value even if a host reuses mutable arrays.
  // A null marker denotes the only admissible source, with no hidden original.
  const manifest = JSON.stringify({
    revision,
    source,
    review: target.review,
    mode: target.mode,
    dialect: target.dialect,
    include,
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
      "Worksheet list or opening sheet changed during export.",
    );
}
