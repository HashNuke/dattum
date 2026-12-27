import { recordBounds } from "./dimensions.js";
import type { XlsxExportReview } from "./index.js";
import { XlsxError } from "./job.js";
import {
  exportRoster,
  exportSettings,
  checkRoster,
  type ExportSettings,
} from "./worksheet-roster.js";
import { pivotParts } from "./pivot-parts.js";
import type { PivotExport } from "./pivot-types.js";
import { tableParts } from "./table-parts.js";
import { outputCells, styleTable } from "./style-table.js";
import {
  address,
  type Workbook,
  type Worksheet,
  type StoredValue,
} from "@dattum/core";
import { strToU8, zipSync } from "fflate";
import { inputLimit } from "./archive.js";
import { pkgNS, typesNS } from "./xml.js";
import { exportDialect, exportPivot } from "./transfer-policy.js";
import { strict, transitional, type Vocabulary } from "./vocabulary.js";
import { safeFormula } from "./formula.js";
import { escapeXml, encodeText } from "./text.js";
import { cellLimit, expandedTextLimit } from "./limit.js";

/** Avoid copying private names or cell contents into host status messages. */
function unsupportedCell(sheet: Worksheet, ref: string, reason: string): never {
  const label =
    sheet.visibility && sheet.visibility !== "visible"
      ? "a hidden worksheet"
      : "“" + sheet.name + "”";
  throw new XlsxError(
    "unsupported",
    "Cannot safely export cell " + ref + " on " + label + ". " + reason,
  );
}

// Worksheet names use SpreadsheetML escapes. Table fields and their
// generated structured references only support ordinary XML escaping.
function label(text: string, kind: "worksheet name" | "table label") {
  try {
    return kind === "worksheet name" ? encodeText(text) : escapeXml(text);
  } catch {
    throw new XlsxError("unsupported", "Unsupported " + kind + " in XLSX.");
  }
}

/** Apply the same formula rule before disclosure and at serialization. */
function checkFormula(sheet: Worksheet, ref: string, formula: string) {
  if (!safeFormula(formula))
    unsupportedCell(
      sheet,
      ref,
      "This formula is outside the XLSX subset. Use simple arithmetic or SUM over one local range.",
    );
}

function countCell(
  budget: { cells: number; text: number },
  value: StoredValue | undefined,
) {
  if (++budget.cells > cellLimit)
    throw new XlsxError("limit", "Too many cells");
  if (typeof value === "string") budget.text += value.length;
  if (budget.text > expandedTextLimit)
    throw new XlsxError("limit", "Too much cell text");
}

function record(
  sheet: Worksheet,
  ref: string,
  value: StoredValue | undefined,
  style?: number,
) {
  const start =
    '<c r="' + ref + '"' + (style !== undefined ? ' s="' + style + '"' : "");
  if (value === undefined) return start + "/>";
  if (typeof value === "string") {
    try {
      return (
        start + ' t="inlineStr"><is><t>' + encodeText(value) + "</t></is></c>"
      );
    } catch {
      unsupportedCell(sheet, ref, "This text is outside XLSX limits.");
    }
  }
  if (typeof value === "boolean")
    return start + ' t="b"><v>' + Number(value) + "</v></c>";
  if (typeof value === "number" && Number.isFinite(value))
    return start + "><v>" + value + "</v></c>";
  if (typeof value === "object") {
    if (
      "error" in value &&
      [
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
      ].includes(value.error)
    )
      return start + ' t="e"><v>' + escapeXml(value.error) + "</v></c>";
    if ("formula" in value) {
      checkFormula(sheet, ref, value.formula);
      return start + "><f>" + escapeXml(value.formula) + "</f></c>";
    }
  }
  unsupportedCell(sheet, ref, "This value cannot be written to XLSX.");
}
function worksheet(
  { sheetNS, relNS }: Vocabulary,
  sheet: Worksheet,
  budget: { cells: number; text: number },
  styles?: Map<number, number>,
  columns?: Map<number, number>,
  rows?: Map<number, number>,
  layout?: { cols: string; merges: string },
  refs = "",
  selected = false,
  includeSheetDimensions = false,
) {
  const { cols = "", merges = "" } = layout ?? {};
  // §18.3.1.35 includes the first cell of each formatted column even
  // without a c record. Omit the optional dimension wherever axis styles
  // or merges could extend the used area beyond the records we emit.
  const bounds =
    includeSheetDimensions && !columns?.size && !rows?.size && !merges
      ? recordBounds()
      : undefined;
  const xml = [
    '<worksheet xmlns="' + sheetNS + (refs ? '" xmlns:r="' + relNS : "") + '">',
    "", // Filled before sheetViews once the last physical cell is known.
    (selected
      ? '<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>'
      : "") +
      cols +
      "<sheetData>",
  ];
  // Merge two sorted streams. Empty formatted rows need a row tag but
  // no placeholder cells, even at the last worksheet coordinate.
  const styled = [...(rows?.keys() ?? [])].sort((a, b) => a - b);
  function rowTag(row: number) {
    const style = rows?.get(row);
    return (
      '<row r="' +
      (row + 1) +
      '"' +
      (style === undefined ? "" : ' s="' + style + '" customFormat="1"')
    );
  }
  let index = 0;
  function emitBefore(row: number) {
    while (index < styled.length && styled[index] < row)
      xml.push(rowTag(styled[index++]) + "/>");
  }
  let last = -1;
  for (const cell of outputCells(sheet, styles)) {
    countCell(budget, cell.value);
    if (last !== cell.row) {
      if (last !== -1) xml.push("</row>");
      last = cell.row;
      emitBefore(last);
      if (styled[index] === last) index++;
      xml.push(rowTag(last) + ">");
    }
    xml.push(
      record(
        sheet,
        address(cell),
        cell.value,
        styles?.get(cell.row * 16384 + cell.column) ??
          rows?.get(cell.row) ??
          columns?.get(cell.column),
      ),
    );
    bounds?.add(cell);
  }
  if (last !== -1) xml.push("</row>");
  emitBefore(1048576);
  xml.push("</sheetData>" + merges + refs + "</worksheet>");
  const ref = bounds?.ref();
  if (ref) xml[1] = '<dimension ref="' + ref + '"/>';
  return strToU8(xml.join(""));
}

function plan(
  book: Workbook,
  mode: "data-only" | "formatted",
  requestedPivot: PivotExport | undefined,
  dialect: Vocabulary["dialect"] | undefined,
  activeSheetId: string | undefined,
  request: (ExportSettings & { manifest?: string }) | undefined,
  review: boolean,
) {
  // Pivot generation may replace a sheet. Validate the incoming roster
  // as well as the final one used to write the window below.
  const target = {
    mode,
    dialect: exportDialect(dialect, book, mode),
    pivot: requestedPivot,
    review,
  } as const;
  const settings = exportSettings(request ?? {});
  const { active, first, manifest } = exportRoster(
    book,
    activeSheetId,
    target,
    settings,
  );
  if (request && "manifest" in request) checkRoster(manifest, request.manifest);
  const pivot = exportPivot(book, mode, requestedPivot);
  const profile = target.dialect === "strict" ? strict : transitional;
  if (book.tables?.length && mode !== "formatted")
    throw new XlsxError("unsupported", "Use formatted export for tables");
  if (book.conditions?.length)
    throw new XlsxError("unsupported", "Cannot export conditional rules");
  return { active, first, manifest, profile, pivot, target, settings };
}

/** Stop at the first unsupported formula. No XML, styles or report
 * reconstruction are needed to explain what the proposed file contains. */
export function reviewExport(
  book: Workbook,
  mode: "data-only" | "formatted",
  pivot: PivotExport | undefined,
  dialect: Vocabulary["dialect"],
  activeSheetId: string | undefined,
  request: ExportSettings & { manifest: string },
): XlsxExportReview {
  const { active } = plan(
    book,
    mode,
    pivot,
    dialect,
    activeSheetId,
    request,
    true,
  );
  let hidden = 0,
    veryHidden = 0;
  const budget = { cells: 0, text: 0 };
  for (const sheet of book.sheets) {
    if (sheet.visibility === "hidden") hidden++;
    if (sheet.visibility === "veryHidden") veryHidden++;
    for (const cell of outputCells(sheet)) {
      const { value } = cell;
      countCell(budget, value);
      if (typeof value === "object" && "formula" in value)
        checkFormula(sheet, address(cell), value.formula);
    }
  }
  return {
    mode,
    dialect,
    openingSheet: book.sheets[active ?? 0].name,
    hidden,
    veryHidden,
  };
}

/** Serialize a fresh package. Deliberately omit cached formula values. */
export function encodeXlsx(
  book: Workbook,
  mode: "data-only" | "formatted" = "data-only",
  requestedPivot?: PivotExport,
  dialect?: Vocabulary["dialect"],
  activeSheetId?: string,
  request?: ExportSettings & { manifest?: string },
) {
  const { active, first, manifest, profile, pivot, target, settings } = plan(
    book,
    mode,
    requestedPivot,
    dialect,
    activeSheetId,
    request,
    false,
  );
  const { sheetNS, relNS } = profile;
  const files: Record<string, Uint8Array> = {};
  const budget = { cells: 0, text: 0 };
  const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
  let types =
    '<Types xmlns="' +
    typesNS +
    '"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' +
    mime +
    'sheet.main+xml"/>';
  let rels = '<Relationships xmlns="' + pkgNS + '">';
  let workbook =
    '<workbook xmlns="' +
    sheetNS +
    '" xmlns:r="' +
    relNS +
    (profile.dialect === "strict" ? '" conformance="strict' : "") +
    '"><workbookPr date1904="' +
    Number(book.dateSystem === 1904) +
    '"/>';
  const table = mode === "formatted" ? styleTable(book, profile) : undefined;
  if (table) {
    files["xl/styles.xml"] = strToU8(table.xml);
    types +=
      '<Override PartName="/xl/styles.xml" ContentType="' +
      mime +
      'styles+xml"/>';
    rels +=
      '<Relationship Id="styles" Type="' +
      relNS +
      '/styles" Target="styles.xml"/>';
  }
  let total = files["xl/styles.xml"]?.length ?? 0;
  let cache = "";
  if (pivot) {
    const p = pivotParts(book, pivot, escapeXml, profile);
    book = p.book;
    cache = p.cache;
    types += p.types;
    rels += p.link;
    Object.assign(files, p.files);
    for (const b of Object.values(p.files)) total += b.length;
  }
  // Select exactly one sheet in a fresh file. The workbook position is
  // zero based even though worksheet part names and sheetIds start at one.
  if (pivot)
    checkRoster(
      exportRoster(book, activeSheetId, target, settings).manifest,
      manifest,
    );
  if (active !== undefined)
    workbook +=
      "<bookViews><workbookView " +
      (first === undefined ? "" : 'firstSheet="' + first + '" ') +
      'activeTab="' +
      active +
      '"/></bookViews>';
  workbook += "<sheets>";
  for (const [index, sheet] of book.sheets.entries()) {
    const id = index + 1;
    const path = "worksheets/sheet" + id + ".xml";
    const native = table?.tables?.length
      ? tableParts(
          table.tables,
          sheet.id,
          (s) => label(s, "table label"),
          profile,
        )
      : undefined;
    if (native?.refs) {
      Object.assign(files, native.files);
      for (const part of Object.values(native.files)) total += part.length;
      total += strToU8(native.rels).length;
      files["xl/worksheets/_rels/sheet" + id + ".xml.rels"] = strToU8(
        native.rels,
      );
      types += native.types;
    }
    const bytes = worksheet(
      profile,
      sheet,
      budget,
      table?.sheets.get(sheet.id),
      table?.columns.get(sheet.id),
      table?.rows.get(sheet.id),
      table?.layouts.get(sheet.id),
      native?.refs,
      index === active,
      settings.includeSheetDimensions,
    );
    total += bytes.length;
    if (bytes.length > 96 * 1024 * 1024 || total > 127 * 1024 * 1024)
      throw new XlsxError("limit", "Expanded workbook exceeds size limit");
    files["xl/" + path] = bytes;
    types +=
      '<Override PartName="/xl/' +
      path +
      '" ContentType="' +
      mime +
      'worksheet+xml"/>';
    rels +=
      '<Relationship Id="r' +
      id +
      '" Type="' +
      relNS +
      '/worksheet" Target="' +
      path +
      '"/>';
    workbook +=
      '<sheet name="' +
      label(sheet.name, "worksheet name") +
      (sheet.visibility && sheet.visibility !== "visible"
        ? '" state="' + sheet.visibility
        : "") +
      '" sheetId="' +
      id +
      '" r:id="r' +
      id +
      '"/>';
  }
  files["[Content_Types].xml"] = strToU8(types + "</Types>");
  files["_rels/.rels"] = strToU8(
    '<Relationships xmlns="' +
      pkgNS +
      '"><Relationship Id="r1" Type="' +
      relNS +
      '/officeDocument" Target="xl/workbook.xml"/></Relationships>',
  );
  files["xl/_rels/workbook.xml.rels"] = strToU8(rels + "</Relationships>");
  files["xl/workbook.xml"] = strToU8(
    workbook + '</sheets><calcPr fullCalcOnLoad="1"/>' + cache + "</workbook>",
  );
  // fflate otherwise reads the clock separately for local and central headers.
  // Crossing a two-second DOS time boundary would produce inconsistent entries.
  const bytes = zipSync(files, { level: 3, mtime: Date.now() });
  if (bytes.length > inputLimit)
    throw new XlsxError("limit", "Compressed workbook exceeds limit");
  return bytes;
}
