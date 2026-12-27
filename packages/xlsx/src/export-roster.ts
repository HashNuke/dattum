import { createWorkbook, type Workbook } from "@dattum/core";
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

/** Capture a value independent of the sheets before structured cloning.
 * Recompute it in the worker and after any sheet replacement. Worksheet
 * IDs are local to the workbook and need not equal part numbers. */
export function exportRoster(book: Workbook, id?: string) {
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
    if (visibility !== undefined && visibility !== "visible")
      throw new XlsxError(
        "unsupported",
        "Cannot save hidden worksheets in a new file.",
      );
    return { id, name, visibility: visibility ?? "visible" };
  });
  // Reuse core identity and name validation without copying any cell data.
  try {
    createWorkbook(entries);
  } catch {
    invalid();
  }
  const active =
    id === undefined
      ? undefined
      : entries.findIndex((sheet) => sheet.id === id);
  if (active === -1) invalid();
  // JSON keeps the manifest by value even if a host reuses mutable arrays.
  // A null marker denotes the only admissible source, with no hidden original.
  const manifest = JSON.stringify({
    revision,
    active,
    sourceHiddenSheets: null,
    sheets: entries,
  });
  return { active, manifest };
}

export function checkRoster(actual: string, expected: string) {
  if (actual !== expected)
    throw new XlsxError(
      "invalid",
      "Worksheet list or opening sheet changed during export.",
    );
}
