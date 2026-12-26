import { readPivot } from "./pivot-read.js";
import type { ImportedPivot } from "./pivot-types.js";
import { readTables, tableTargets, tableMime } from "./table-parts.js";
import { numericStyles } from "./numeric-styles.js";
import {
  createWorkbook,
  parseAddress,
  type Scalar,
  type StoredCell,
  type SheetSource,
} from "@dattam/core";
import { safeFormula } from "./formula.js";
import { unpack } from "./archive.js";
import {
  scan,
  relationships,
  attribute,
  sheetNS,
  relNS,
  typesNS,
  type Parts,
} from "./xml.js";

const rich = "Rich text becomes plain text.";
const formulaWarning =
  "Formulas use unverified cached values and are read-only.";
const cellPath = "worksheet/sheetData/row/c";
const limit = 1_000_000;

function decodeText(text: string) {
  return text.replace(/_x([0-9a-f]{4})_/gi, (_, code) =>
    String.fromCharCode(parseInt(code, 16)),
  );
}
function encoded(text: string) {
  if (text.length > 32767 * 7) throw Error("Encoded text exceeds limit");
  return text;
}
function checked(text: string) {
  if (text.length > 32767) throw Error("Cell text exceeds 32767 characters");
  return text;
}
function strings(parts: Parts, warnings: Set<string>) {
  const values: string[] = [];
  let current = "";
  if (parts.has("xl/sharedStrings.xml")) {
    scan(
      parts,
      "xl/sharedStrings.xml",
      sheetNS,
      "sst",
      (path) => {
        if (path === "sst/si") current = "";
        if (path === "sst/si/r") warnings.add(rich);
      },
      (path, text) => {
        if (path === "sst/si/t" || path === "sst/si/r/t")
          current = encoded(current + text);
        if (path === "sst/si") {
          if (values.length >= limit) throw Error("Too many shared strings");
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
  shared: string[],
  warnings: Set<string>,
  sheetId: string,
  styles: ReturnType<typeof numericStyles>,
  refs: string[],
  budget: { cells: number; text: number; blocked: Set<string> },
) {
  const cells: StoredCell[] = [];
  const columns = new Set<number>();
  let tableCount: number | undefined;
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
      if (path === "worksheet/tableParts") {
        if (tableCount !== undefined) throw Error("Duplicate table parts");
        tableCount = Number(tag.attributes.count?.value ?? -1);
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
      if (path === "worksheet/sheetData/row") {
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
        if (
          tag.attributes.hidden?.value === "1" ||
          tag.attributes.hidden?.value === "true"
        )
          throw Error("Hidden rows are unsupported");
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
        if (["1", "true"].includes(tag.attributes.hidden?.value))
          throw Error("Hidden columns are unsupported");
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
        if (++budget.cells > limit) throw Error("Too many cells");
        position = parseAddress(attribute(tag, "r"));
        const key = position.row * 16384 + position.column;
        if (position.row !== row || key <= previous)
          throw Error("Invalid or duplicate cell position");
        previous = key;
        type = tag.attributes.t?.value ?? "n";
        raw = undefined;
        formula = undefined;
        styles.add(sheetId, position, tag.attributes.s?.value);
      } else if (path === cellPath + "/f") {
        if (
          formula !== undefined ||
          tag.attributes.si ||
          tag.attributes.ref ||
          (tag.attributes.t && tag.attributes.t.value !== "normal")
        )
          throw Error("Shared, array or duplicate formulas are unsupported");
        warnings.add(formulaWarning);
      } else if (path === cellPath + "/is") {
        if (type !== "inlineStr" || raw !== undefined)
          throw Error("Invalid inline string");
        raw = "";
      } else if (path === cellPath + "/is/r") warnings.add(rich);
    },
    (path, text) => {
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
        if (typeof scalar === "string") budget.text += scalar.length;
        if (budget.text > 32 * 1024 * 1024)
          throw Error("Expanded cell text exceeds workbook limit");
        if (formula !== undefined)
          cells.push({ ...position, value: { formula, cached: scalar } });
        else if (scalar !== undefined)
          cells.push({ ...position, value: scalar });
      }
    },
  );
  if (
    tableCount !== undefined &&
    tableCount !== -1 &&
    tableCount !== refs.length
  )
    throw Error("Invalid table count");
  if (!hasData) throw Error("Missing worksheet data");
  return cells;
}

const unsupportedFormula =
  "Formula outside the supported arithmetic and single-range SUM subset.";
const preservePivot = "Pivot data cannot be saved safely.";
/** Never resolve external resources. Pivot verification recalculates local arithmetic in a temporary workbook. */
export async function decodeXlsx(bytes: Uint8Array<ArrayBuffer>) {
  const parts = await unpack(bytes);
  const warnings = new Set<string>();
  const blocked = new Set<string>();
  const preserveTable =
    "Imported tables require the original package for preservation.";
  for (const file of parts.keys()) {
    if (file.startsWith("xl/tables/")) blocked.add(preserveTable);
    if (
      /vbaProject|externalLinks|connections|embeddings|macrosheets/i.test(file)
    )
      throw Error("Active or linked workbook content is unsupported");
    if (/pivot|slicer/i.test(file)) blocked.add(preservePivot);
    if (
      file.endsWith(".rels") &&
      file !== "_rels/.rels" &&
      file !== "xl/_rels/workbook.xml.rels"
    ) {
      for (const link of relationships(parts, file).values()) {
        if (link.type.includes("/pivot")) blocked.add(preservePivot);
        if (link.type === relNS + "/table") blocked.add(preserveTable);
      }
      warnings.add("Sheet attachments, comments and drawings are omitted.");
    }
  }
  const content = new Set<string>(),
    targets = new Map<string, string[]>();
  let valid = false;
  scan(parts, "[Content_Types].xml", typesNS, "Types", (path, tag) => {
    if (tag.attributes.ContentType?.value.includes(".pivot"))
      blocked.add(preservePivot);
    if (tag.attributes.ContentType?.value === tableMime)
      blocked.add(preserveTable);
    if (
      path === "Types/Override" &&
      tag.attributes.ContentType?.value === tableMime
    )
      content.add(attribute(tag, "PartName").slice(1));
    if (
      path === "Types/Override" &&
      tag.attributes.PartName?.value === "/xl/workbook.xml"
    )
      valid =
        attribute(tag, "ContentType") ===
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
  });
  const roots = [...relationships(parts, "_rels/.rels").values()].filter(
    (r) => r.type === relNS + "/officeDocument",
  );
  if (
    !valid ||
    roots.length !== 1 ||
    !/^\/?xl\/workbook\.xml$/.test(roots[0].target)
  )
    throw Error("Expected an XLSX workbook");
  const links = relationships(parts, "xl/_rels/workbook.xml.rels");
  for (const link of links.values())
    if (link.type.includes("/pivot")) blocked.add(preservePivot);
  const stringLinks = [...links.values()].filter(
    (link) => link.type === relNS + "/sharedStrings",
  );
  if (
    stringLinks.length !== Number(parts.has("xl/sharedStrings.xml")) ||
    stringLinks.some(
      (link) =>
        !["sharedStrings.xml", "/xl/sharedStrings.xml"].includes(link.target),
    )
  )
    throw Error("Invalid shared string relationship");
  const styles = numericStyles(parts, links, warnings);
  const shared = strings(parts, warnings);
  const sources: SheetSource[] = [];
  const used = new Set<string>();
  const budget = { cells: 0, text: 0, blocked };
  let dateSystem: 1900 | 1904 = 1900;
  scan(parts, "xl/workbook.xml", sheetNS, "workbook", (path, tag) => {
    if (
      path === "workbook/workbookPr" &&
      ["1", "true"].includes(tag.attributes.date1904?.value)
    )
      dateSystem = 1904;
    if (path === "workbook/pivotCaches") blocked.add(preservePivot);
    if (path === "workbook/definedNames/definedName")
      blocked.add("Defined names cannot be saved safely.");
    if (path !== "workbook/sheets/sheet") return;
    if (sources.length >= 128) throw Error("Too many worksheets");
    if (tag.attributes.state && tag.attributes.state.value !== "visible")
      throw Error("Hidden worksheets are unsupported");
    const ref = Object.values(tag.attributes).find(
      (a) => a.uri === relNS && a.local === "id",
    );
    const link = ref && links.get(ref.value);
    if (!link || link.type !== relNS + "/worksheet")
      throw Error("Missing worksheet relationship");
    const file = link.target.startsWith("/")
      ? link.target.slice(1)
      : "xl/" + link.target;
    if (used.has(file) || !/^xl\/worksheets\/[^/]+\.xml$/.test(file))
      throw Error("Invalid worksheet target");
    used.add(file);
    const refs: string[] = [];
    sources.push({
      id: attribute(tag, "sheetId"),
      name: decodeText(attribute(tag, "name")),
      cells: worksheet(
        parts,
        file,
        shared,
        warnings,
        attribute(tag, "sheetId"),
        styles,
        refs,
        budget,
      ),
    });
    if (refs.length)
      targets.set(attribute(tag, "sheetId"), tableTargets(parts, file, refs));
  });
  const book = createWorkbook(sources, dateSystem, styles.ranges);
  const workbook = targets.size
    ? readTables(book, parts, targets, blocked, content)
    : book;
  let pivot: ImportedPivot | undefined;
  if (blocked.has(preservePivot)) {
    try {
      if (blocked.has(unsupportedFormula)) throw Error(unsupportedFormula);
      pivot = readPivot(parts, workbook, [...used]);
    } catch {
      warnings.add(
        "Pivot layout or cache unsupported. Only worksheet values are shown.",
      );
    }
  }
  return { workbook, pivot, warnings: [...warnings], blocked: [...blocked] };
}
