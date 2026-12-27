import type { SaxesTagNS } from "saxes";
import type {
  XlsxCompatibilityPart,
  XlsxObservedPart as PartLink,
} from "./part-types.js";
import { readPivot } from "./pivot-read.js";
import type { ImportedPivot } from "./pivot-types.js";
import { declaredCount, readTables, tableMime } from "./table-parts.js";
import { numericStyles } from "./numeric-styles.js";
import {
  createWorkbook,
  parseAddress,
  type Scalar,
  type StoredCell,
  type SheetSource,
} from "@dattum/core";
import { safeFormula } from "./formula.js";
import { unpack } from "./archive.js";
import { scan, attribute, type Parts } from "./xml.js";
import { openPackage } from "./opc.js";
import { strict, type Vocabulary } from "./vocabulary.js";
import { InputIssue } from "./input-issue.js";
import { observeDimensions, type XlsxSheetDimension } from "./dimensions.js";
import { openingView } from "./opening.js";
import { decodeText } from "./text.js";
import { expandedTextLimit, cellLimit } from "./limit.js";

const phonetic = "Phonetic annotations are omitted.";
const heights = "Stored row heights are omitted.";
const rich = "Rich text becomes plain text.";
const formulaWarning =
  "Formulas use unverified cached values and are read-only.";
const cellPath = "worksheet/sheetData/row/c";

// xsd:boolean collapses XML whitespace. Treat an unknown spelling as
// potentially hidden or locked. Calc emits an empty workbookProtection
// element, whose absent lock attributes all default to false.
function activeFlag(raw: string | undefined) {
  return raw !== undefined && !/^[\t\n\r ]*(0|false)[\t\n\r ]*$/.test(raw);
}
function locked(tag: SaxesTagNS, ...flags: string[]) {
  return flags.some((key) => activeFlag(tag.attributes[key]?.value));
}

function encoded(text: string) {
  if (text.length > 32767 * 7)
    throw new InputIssue("limit", "Encoded text exceeds limit");
  return text;
}
function checked(text: string) {
  if (text.length > 32767)
    throw new InputIssue("limit", "Cell text exceeds 32767 characters");
  return text;
}
function strings(
  parts: Parts,
  file: string | undefined,
  { sheetNS }: Vocabulary,
  warnings: Set<string>,
) {
  const values: string[] = [];
  let current = "";
  if (file) {
    scan(
      parts,
      file,
      sheetNS,
      "sst",
      (path) => {
        if (path === "sst/si") current = "";
        if (path === "sst/si/r") warnings.add(rich);
        if (path === "sst/si/rPh") warnings.add(phonetic);
      },
      (path, text) => {
        if (path === "sst/si/t" || path === "sst/si/r/t")
          current = encoded(current + text);
        if (path === "sst/si") {
          if (values.length >= cellLimit)
            throw new InputIssue("limit", "Too many shared strings");
          values.push(checked(decodeText(current)));
        }
      },
    );
  }
  return values;
}

function literal(type: string, text: string, shared: string[]): Scalar {
  switch (type) {
    case "s":
      if (/^\d+$/.test(text) && shared[Number(text)] !== undefined)
        return shared[Number(text)];
      break;
    case "str":
    case "inlineStr":
      return checked(decodeText(text));
    case "e":
      if (text) return { error: checked(text) };
      break;
    case "b":
      if (text === "1" || text === "0") return text === "1";
      break;
    case "n":
      if (
        /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text) &&
        Number.isFinite(Number(text))
      )
        return Number(text);
  }
  throw Error("Invalid or unsupported cell value of type " + type);
}

function worksheet(
  parts: Parts,
  file: string,
  { sheetNS, relNS }: Vocabulary,
  shared: string[],
  warnings: Set<string>,
  sheetId: string,
  styles: ReturnType<typeof numericStyles>,
  refs: string[],
  budget: {
    cells: number;
    text: number;
    blocked: Set<string>;
    protected: boolean;
  },
  view: ReturnType<typeof openingView>,
  reports: XlsxSheetDimension[],
) {
  const dimensions = observeDimensions(sheetId);
  const cells: StoredCell[] = [];
  const columns = new Set<number>();
  let tableCount: number | null | undefined;
  let previous = -1,
    row = -1,
    hasData = false;
  let position: ReturnType<typeof parseAddress>,
    type = "",
    raw: string | undefined,
    formula: string | undefined;
  scan(
    parts,
    file,
    sheetNS,
    "worksheet",
    (path, tag) => {
      dimensions.open(path, tag.attributes.ref?.value);
      if (path === "worksheet/sheetViews/sheetView") view.sheet(sheetId, tag);
      if (path === "worksheet/sheetProtection")
        budget.protected ||= locked(tag, "sheet", "objects", "scenarios");
      if (path === "worksheet/hyperlinks")
        warnings.add("Worksheet hyperlinks are omitted.");
      if (path === "worksheet/tableParts") {
        if (tableCount !== undefined) throw Error("Duplicate table parts");
        tableCount = declaredCount(tag.attributes.count?.value);
      }
      if (path === "worksheet/tableParts/tablePart") {
        const id = Object.values(tag.attributes).find(
          (a) => a.uri === relNS && a.local === "id",
        )?.value;
        if (!id || refs.length >= 32) throw Error("Invalid table reference");
        refs.push(id);
      }
      if (path === "worksheet/sheetData") {
        if (hasData) throw Error("Duplicate worksheet data");
        hasData = true;
      }
      if (path === "worksheet/sheetFormatPr") {
        // zeroHeight is the sheet-wide hidden default, not a row metric.
        if (activeFlag(tag.attributes.zeroHeight?.value))
          throw new InputIssue("unsupported", "Hidden rows are unsupported");
        if (tag.attributes.defaultRowHeight) warnings.add(heights);
      }
      if (path === "worksheet/sheetData/row") {
        if (tag.attributes.ht) warnings.add(heights);
        const index = Number(attribute(tag, "r")) - 1;
        if (!Number.isInteger(index) || index <= row || index >= 1048576)
          throw Error("Invalid row index");
        row = index;
        styles.row(
          sheetId,
          row,
          tag.attributes.customFormat?.value,
          tag.attributes.s?.value,
        );
        if (activeFlag(tag.attributes.hidden?.value))
          throw new InputIssue("unsupported", "Hidden rows are unsupported");
      }
      if (
        path === "worksheet/cols" ||
        path === "worksheet/mergeCells" ||
        path === "worksheet/conditionalFormatting" ||
        path === "worksheet/dataValidations"
      )
        warnings.add(
          "Column widths, merges, validation and conditional formatting are omitted.",
        );
      if (path === "worksheet/cols/col") {
        if (activeFlag(tag.attributes.hidden?.value))
          throw new InputIssue("unsupported", "Hidden columns are unsupported");
        const start = attribute(tag, "min"),
          end = attribute(tag, "max");
        const first = Number(start),
          last = Number(end);
        if (
          hasData ||
          !/^\d{1,5}$/.test(start) ||
          !/^\d{1,5}$/.test(end) ||
          first < 1 ||
          last > 16384 ||
          last < first
        )
          throw Error("Invalid column range");
        for (let i = first; i <= last; i++) {
          if (columns.has(i)) throw Error("Overlapping column ranges");
          columns.add(i);
        }
        const style = tag.attributes.style?.value;
        if (style !== undefined)
          styles.column(sheetId, first - 1, last - first + 1, style);
      }
      if (path === cellPath) {
        // Part 1 §18.3.1.4. Index zero can refer to an actual record.
        // A displayed scalar cannot carry the referenced cell or value data.
        if (tag.attributes.vm || tag.attributes.cm)
          budget.blocked.add("Cell metadata requires the original file.");
        if (++budget.cells > cellLimit)
          throw new InputIssue("limit", "Too many cells");
        position = parseAddress(attribute(tag, "r"));
        const key = position.row * 16384 + position.column;
        if (position.row !== row || key <= previous)
          throw Error("Invalid or duplicate cell position");
        previous = key;
        type = tag.attributes.t?.value ?? "n";
        if (type === "d")
          throw new InputIssue("unsupported", "ISO date cells are unsupported");
        raw = undefined;
        formula = undefined;
        styles.add(sheetId, position, tag.attributes.s?.value);
      } else if (path === cellPath + "/f") {
        if (formula !== undefined) throw Error("Duplicate cell formula");
        if (
          tag.attributes.si ||
          tag.attributes.ref ||
          (tag.attributes.t && tag.attributes.t.value !== "normal")
        )
          throw new InputIssue(
            "unsupported",
            "Shared and array formulas are unsupported",
          );
        warnings.add(formulaWarning);
      } else if (path === cellPath + "/is") {
        if (type !== "inlineStr" || raw !== undefined)
          throw Error("Invalid inline string");
        raw = "";
      } else if (path === cellPath + "/is/r") warnings.add(rich);
      else if (path === cellPath + "/is/rPh") warnings.add(phonetic);
    },
    (path, text) => {
      dimensions.close(path, text);
      if (path === cellPath + "/v") {
        if (raw !== undefined || type === "inlineStr")
          throw Error("Invalid duplicate value");
        raw = text;
      } else if (path === cellPath + "/is/t" || path === cellPath + "/is/r/t")
        raw = encoded((raw ?? "") + text);
      else if (path === cellPath + "/f") {
        if (!text.trim() || text.length > 8192) throw Error("Invalid formula");
        formula = text;
        if (!safeFormula(text)) budget.blocked.add(unsupportedFormula);
      } else if (path === cellPath) {
        if (type === "inlineStr") raw ??= "";
        const scalar =
          raw === undefined ||
          (raw === "" && type !== "str" && type !== "inlineStr")
            ? undefined
            : literal(type, raw, shared);
        // Record the position even if a style-only cell has no scalar to store.
        dimensions.record(
          position,
          scalar !== undefined || formula !== undefined,
        );
        if (typeof scalar === "string") budget.text += scalar.length;
        if (budget.text > expandedTextLimit)
          throw new InputIssue(
            "limit",
            "Expanded cell text exceeds workbook limit",
          );
        if (formula !== undefined)
          cells.push({ ...position, value: { formula, cached: scalar } });
        else if (scalar !== undefined)
          cells.push({ ...position, value: scalar });
      }
    },
  );
  if (
    tableCount !== undefined &&
    tableCount !== null &&
    tableCount !== refs.length
  )
    throw Error("Invalid table count");
  if (!hasData) throw Error("Missing worksheet data");
  reports.push(dimensions.finish());
  return cells;
}

const unsupportedFormula =
  "Formula outside the supported arithmetic and single-range SUM subset.";
const preservePivot = "Pivot data cannot be saved safely.";
/** Never resolve external resources. Pivot verification recalculates local arithmetic in a temporary workbook. */
export async function decodeXlsx(
  bytes: Uint8Array<ArrayBuffer>,
  includeHiddenSheets = false,
) {
  return decodeParts(await unpack(bytes), readPivot, includeHiddenSheets)
    .document;
}

/** Keep the resolved package graph alongside its projection for operations
 * that need to bind cells to the exact source entries. Only the ordinary
 * document crosses the import worker boundary.
 *
 * Only ordinary import reconstructs pivot layouts. A reviewed copy checks
 * the package graph and blocked features independently. It never needs the
 * report generator or a calculation to decide that an edit is unsupported.
 */
export function decodeParts(
  parts: Parts,
  projectPivot?: typeof readPivot,
  includeHiddenSheets = false,
) {
  parts.compatibility = new Map();
  const pkg = openPackage(parts);
  const view = openingView();
  const document = readWorkbook(
    parts,
    pkg,
    view,
    includeHiddenSheets,
    projectPivot,
  );
  return { pkg, document, view };
}

function readWorkbook(
  parts: Parts,
  pkg: ReturnType<typeof openPackage>,
  view: ReturnType<typeof openingView>,
  includeHiddenSheets: boolean,
  projectPivot?: typeof readPivot,
) {
  const warnings = new Set<string>();
  const blocked = new Set<string>();
  const preserveTable =
    "Imported tables require the original package for preservation.";
  const { profile, workbook: main } = pkg;
  if (pkg.signatureParts.size)
    blocked.add(
      "Package signature markers require the original file. Edited downloads are unavailable.",
    );
  if (pkg.external.length) warnings.add("Worksheet hyperlinks are omitted.");
  const { sheetNS, relNS, dialect } = profile;
  const content = new Set<string>(),
    targets = new Map<string, string[]>();
  for (const [file, mime] of pkg.types) {
    if (file.startsWith("xl/tables/") || mime.toLowerCase() === tableMime) {
      blocked.add(preserveTable);
      if (mime.toLowerCase() === tableMime) content.add(file);
    }
    if (/pivot|slicer/i.test(file) || /pivot|slicer/i.test(mime))
      blocked.add(preservePivot);
  }
  for (const [owner, outgoing] of pkg.links) {
    if (owner && owner !== main.path && outgoing.size)
      warnings.add("Sheet attachments, comments and drawings are omitted.");
    for (const link of outgoing.values()) {
      if (link.type.includes("/pivot")) blocked.add(preservePivot);
      if (link.type === relNS + "/table") blocked.add(preserveTable);
    }
  }
  const links = pkg.links.get(main.path);
  if (!links) throw Error("Missing workbook relationship part");
  const observedParts: PartLink[] = [main];
  function mapped(kind: string) {
    const files = [...links!.values()].filter(
      (link) => link.type === relNS + "/" + kind,
    );
    if (files.length > 1)
      throw new InputIssue(
        "conflict",
        "Duplicate workbook relationship for " + kind,
      );
    if (files.length) observedParts.push(files[0]);
    return files[0]?.path;
  }
  const styles = numericStyles(parts, mapped("styles"), profile, warnings);
  const shared = strings(parts, mapped("sharedStrings"), profile, warnings);
  const sources: SheetSource[] = [];
  const reports: XlsxSheetDimension[] = [];
  const used = new Set<string>();
  const budget = { cells: 0, text: 0, blocked, protected: false };
  let hidden = 0,
    veryHidden = 0;
  let dateSystem: 1900 | 1904 = 1900;
  let declaration: Vocabulary["dialect"] | "undeclared" = "undeclared";
  scan(parts, main.path, sheetNS, "workbook", (path, tag) => {
    view.workbook(path, tag);
    if (path === "workbook/workbookProtection")
      budget.protected ||= locked(
        tag,
        "lockStructure",
        "lockWindows",
        "lockRevision",
      );
    if (path === "workbook") {
      const value = tag.attributes.conformance?.value;
      if (value !== undefined) {
        if (value !== dialect)
          throw new InputIssue(
            "conflict",
            "Workbook conformance disagrees with its dialect",
          );
        declaration = dialect;
      } else if (profile === strict) {
        // ECMA-376 Part 1 §18.2.27 specifies a Transitional default.
        warnings.add(
          "Strict namespaces observed with undeclared conformance. The default is Transitional.",
        );
      }
    }
    if (path === "workbook/workbookPr") {
      const mode = tag.attributes.dateCompatibility?.value;
      if (mode !== undefined && !["true", "1"].includes(mode))
        throw new InputIssue(
          "unsupported",
          "Unsupported workbook date compatibility mode",
        );
      if (["1", "true"].includes(tag.attributes.date1904?.value))
        dateSystem = 1904;
    }
    // A data-only file drops display formats and requests recalculation.
    // Even ordinary arithmetic can change under these nondefault settings.
    if (
      path === "workbook/calcPr" &&
      (!["true", "1"].includes(
        tag.attributes.fullPrecision?.value.trim() ?? "1",
      ) ||
        !["false", "0"].includes(tag.attributes.iterate?.value.trim() ?? "0"))
    )
      blocked.add("Calculation settings require the original file.");
    if (path === "workbook/pivotCaches") blocked.add(preservePivot);
    if (path === "workbook/definedNames/definedName")
      blocked.add("Defined names cannot be saved safely.");
    if (path !== "workbook/sheets/sheet") return;
    if (sources.length >= 128)
      throw new InputIssue("limit", "Too many worksheets");
    // ST_SheetState is case-sensitive. Keep the physical order and IDs
    // intact for activeTab, defined references and hidden formula owners.
    const visibility = tag.attributes.state?.value ?? "visible";
    if (visibility !== "visible") {
      if (
        includeHiddenSheets !== true ||
        (visibility !== "hidden" && visibility !== "veryHidden")
      )
        throw new InputIssue("unsupported", "Unsupported worksheet visibility");
      hidden++;
      if (visibility === "veryHidden") veryHidden++;
    }
    const ref = Object.values(tag.attributes).find(
      (a) => a.uri === relNS && a.local === "id",
    );
    const link = ref && links.get(ref.value);
    if (!link) throw Error("Missing worksheet relationship");
    if (link.type !== relNS + "/worksheet")
      throw new InputIssue("unsupported", "Unsupported sheet type");
    const file = link.path;
    if (used.has(file)) throw Error("Invalid duplicate worksheet target");
    used.add(file);
    observedParts.push(link);
    const refs: string[] = [];
    sources.push({
      id: attribute(tag, "sheetId"),
      name: decodeText(attribute(tag, "name")),
      visibility,
      cells: worksheet(
        parts,
        file,
        profile,
        shared,
        warnings,
        attribute(tag, "sheetId"),
        styles,
        refs,
        budget,
        view,
        reports,
      ),
    });
    if (refs.length) {
      blocked.add(preserveTable);
      const tables = refs.map((id) => {
        const target = pkg.links.get(file)?.get(id);
        if (!target || target.type !== relNS + "/table")
          throw Error("Invalid table relationship");
        observedParts.push(target);
        return target.path;
      });
      targets.set(attribute(tag, "sheetId"), tables);
    }
  });
  if (hidden === sources.length)
    throw new InputIssue("corrupt", "No visible worksheet definition");
  if (hidden) {
    // The local editor cannot enforce file protection or preserve the
    // original privileges when a host later makes hidden data visible.
    if (budget.protected)
      throw new InputIssue("protected", "Protected workbook");
    blocked.add(
      "The original retains " +
        hidden +
        (hidden === 1 ? " hidden worksheet." : " hidden worksheets."),
    );
  }
  const book = createWorkbook(sources, dateSystem, styles.ranges);
  const workbook = targets.size
    ? readTables(book, parts, targets, blocked, content, profile)
    : book;
  let pivot: ImportedPivot | undefined;
  if (projectPivot && blocked.has(preservePivot)) {
    try {
      pivot = projectPivot(
        parts,
        workbook,
        [...used],
        pkg,
        observedParts,
        !blocked.has(unsupportedFormula),
      );
    } catch (error) {
      if (error instanceof InputIssue) throw error;
      warnings.add(
        "Pivot layout or cache unsupported. Only worksheet values are shown.",
      );
    }
  }
  const compatibility = parts.compatibility!;
  const partCount = compatibility.size;
  const details: XlsxCompatibilityPart[] = [];
  if (partCount) {
    // Use the physical archive order shared by the separate inspector.
    // Worksheet callbacks may have finished before their parent workbook.
    let index = -1;
    for (const file of parts.keys()) {
      index++;
      const item = compatibility.get(file);
      if (!item) continue;
      const { alternatives, office, ...change } = item;
      if (file === main.path && change.extensions)
        warnings.add("Workbook extensions are omitted from data-only copies.");
      if (
        office.attributes ||
        office.paths ||
        office.revisions ||
        office.styles
      )
        warnings.add(
          "Data-only copies omit Office metadata such as layout, revision IDs and file locations.",
        );
      // Count all omissions, including mixed or undisclosed parts. Never
      // let one recognized property mask an unknown effect on the same part.
      const blocksCopy =
        (file !== main.path && change.extensions !== office.styles) ||
        change.ignoredElements !== office.revisions ||
        change.ignoredAttributes !== office.attributes ||
        change.promoted > 0 ||
        alternatives !== office.paths ||
        change.choices > 0 ||
        change.fallbacks > 0;
      if (blocksCopy)
        blocked.add(
          "Compatibility markup may affect data. Keep the original file.",
        );
      // Bound the details only. Part 129 can still block a copy.
      if (details.length < 128)
        details.push({
          index,
          ...change,
          noSelection: alternatives - change.choices - change.fallbacks,
          blocksCopy,
        });
    }
  }
  return {
    workbook: hidden
      ? Object.freeze({
          ...workbook,
          sourceHiddenSheets: Object.freeze({
            hidden: hidden - veryHidden,
            veryHidden,
          }),
        })
      : workbook,
    sheetDimensions: Object.freeze(reports),
    ...view.resolve(workbook, warnings),
    pivot,
    dialect,
    declaration,
    edition: "unknown" as const,
    observedParts,
    ...(partCount
      ? {
          compatibility: {
            partCount,
            parts: details,
            truncated: partCount > details.length,
          },
        }
      : {}),
    warnings: [...warnings],
    blocked: [...blocked],
  };
}
