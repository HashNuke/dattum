import {
  createSpreadsheet,
  createWorkbook,
  parseAddress,
  storedCells,
  type Workbook,
  type PivotDefinition,
} from "@dattam/core";
import { pivotParts } from "./pivot-parts.js";
import {
  scan,
  relationships,
  attribute,
  sheetNS,
  relNS,
  typesNS,
  type Parts,
} from "./xml.js";

/** Validated layout from a local worksheet and its matching cache. Preserve the original file for a lossless download. */
export type ImportedPivot = Readonly<{
  /** Local ID of the source worksheet. */
  sourceSheetId: string;
  /** A1 rectangle including headers. */
  range: string;
  /** Local ID of the worksheet containing the report. */
  sheetId: string;
  /** Validated fields for a fresh local calculation. */
  definition: PivotDefinition;
}>;
function check(ok: unknown): asserts ok {
  if (!ok) throw Error("Unsupported pivot");
}
const cache = "xl/pivotCache/pivotCacheDefinition1.xml",
  report = "xl/pivotTables/pivotTable1.xml",
  records = "xl/pivotCache/pivotCacheRecords1.xml";
const entries = [
  [cache, "pivotCacheDefinition"],
  [report, "pivotTableDefinition"],
  [records, "pivotCacheRecords"],
] as const;
function relId(tag: Parameters<typeof attribute>[0]) {
  return Object.values(tag.attributes).find(
    (a) => a.uri === relNS && a.local === "id",
  )?.value;
}
// Compare typed dictionaries, record indexes and item order against an independent
// recomputation from the cells. Ignore only known presentation differences in Calc.
function signature(parts: Parts, file: string, root: string) {
  const tokens: string[] = [];
  scan(parts, file, sheetNS, root, (path, tag) => {
    check(tokens.length < 200000);
    if (path === "pivotTableDefinition/pivotTableStyleInfo") return;
    if (tag.local === "pivotTableDefinition")
      check(["0", "false"].includes(tag.attributes.dataOnRows?.value ?? "0"));
    const attrs = Object.values(tag.attributes).flatMap((a) => {
      if (
        a.name.startsWith("xmlns") ||
        (path === "pivotCacheDefinition" && a.uri === relNS && a.local === "id")
      )
        return [];
      if (
        tag.local === "pivotTableDefinition" &&
        [
          "name",
          "dataOnRows",
          "applyNumberFormats",
          "applyBorderFormats",
          "applyFontFormats",
          "applyPatternFormats",
          "applyAlignmentFormats",
          "applyWidthHeightFormats",
          "showDrill",
          "useAutoFormatting",
          "itemPrintTitles",
          "indent",
          "outline",
          "outlineData",
          "compact",
          "compactData",
        ].includes(a.name)
      )
        return [];
      if (a.name === "numFmtId" || a.name === "containsInteger") return [];
      if (
        tag.local === "x" &&
        a.name === "v" &&
        a.value === "0" &&
        path.includes("Items/i/")
      )
        return [];
      return [[a.name, a.value]];
    });
    tokens.push(JSON.stringify([path, attrs.sort()]));
  });
  return tokens.join("\n");
}
export function readPivot(
  parts: Parts,
  book: Workbook,
  files: string[],
): ImportedPivot {
  const links = new Map<string, string>();
  for (const file of parts.keys()) {
    if (!file.endsWith(".rels")) continue;
    for (const [id, r] of relationships(parts, file)) {
      if (!r.type.includes("/pivot")) continue;
      const key = file + "|" + r.type.slice(relNS.length + 1);
      check(r.type.startsWith(relNS + "/") && !links.has(key));
      links.set(key, id + "|" + r.target);
    }
  }
  function linked(file: string, type: string, target: string, id?: string) {
    const key = file + "|" + type;
    const value = links.get(key);
    check(value && value === (id ?? value.split("|")[0]) + "|" + target);
    links.delete(key);
  }
  let count = 0;
  scan(parts, "xl/workbook.xml", sheetNS, "workbook", (path, t) => {
    if (path !== "workbook/pivotCaches/pivotCache") return;
    check(++count === 1 && attribute(t, "cacheId") === "1" && relId(t));
    linked(
      "xl/_rels/workbook.xml.rels",
      "pivotCacheDefinition",
      "pivotCache/pivotCacheDefinition1.xml",
      relId(t),
    );
  });
  check(count === 1);
  linked(
    "xl/pivotTables/_rels/pivotTable1.xml.rels",
    "pivotCacheDefinition",
    "../pivotCache/pivotCacheDefinition1.xml",
  );
  let range = "",
    sheet = "";
  scan(parts, cache, sheetNS, "pivotCacheDefinition", (path, t) => {
    if (path === "pivotCacheDefinition") {
      check(relId(t));
      linked(
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
        "pivotCacheRecords",
        "pivotCacheRecords1.xml",
        relId(t),
      );
    }
    if (path === "pivotCacheDefinition/cacheSource/worksheetSource") {
      sheet = attribute(t, "sheet");
      range = attribute(t, "ref");
    }
  });
  const target = files.findIndex((f) =>
    links.has(
      f.replace("worksheets/", "worksheets/_rels/") + ".rels|pivotTable",
    ),
  );
  check(target >= 0);
  linked(
    files[target].replace("worksheets/", "worksheets/_rels/") + ".rels",
    "pivotTable",
    "../pivotTables/pivotTable1.xml",
  );
  check(!links.size);
  const types = new Set<string>();
  scan(parts, "[Content_Types].xml", typesNS, "Types", (_, t) => {
    const mime = t.attributes.ContentType?.value;
    if (!mime?.includes(".pivot")) return;
    const name = attribute(t, "PartName").slice(1);
    check(
      entries.some(([f]) => f === name) &&
        !types.has(name) &&
        mime ===
          "application/vnd.openxmlformats-officedocument.spreadsheetml." +
            name.split("/").at(-1)!.replace("1.xml", "+xml"),
    );
    types.add(name);
  });
  check(types.size === 3);
  const src = book.sheets.find((s) => s.name === sheet),
    dest = book.sheets[target];
  check(src && src !== dest);
  const [a, b] = range.split(":").map(parseAddress);
  const rows = b.row - a.row + 1,
    columns = b.column - a.column + 1;
  check(rows > 1 && columns > 2 && (rows - 1) * columns <= 50000);
  const sheets = book.sheets.slice();
  sheets[target] = createWorkbook([{ id: dest.id, name: dest.name }]).sheets[0];
  const editor = createSpreadsheet({
    workbook: {
      ...book,
      sheets,
      formats: book.formats?.filter((f) => f.sheetId !== dest.id),
    },
  });
  const matches = book.tables?.filter(
    (t) =>
      t.sheetId === src.id &&
      t.row === a.row &&
      t.column === a.column &&
      t.rows === rows &&
      t.columns === columns,
  );
  if (!matches?.length)
    editor.defineTable(editor.getChangeRevision(), {
      ...a,
      name: "PivotSource",
      sheetId: src.id,
      rows,
      columns,
    });
  const checked = editor.getWorkbook();
  const table = matches?.[0] ?? checked.tables!.at(-1)!;
  let row = "",
    column = "",
    value = "";
  scan(parts, report, sheetNS, "pivotTableDefinition", (path, t) => {
    if (path.endsWith("/rowFields/field"))
      row = table.fields[Number(attribute(t, "x"))];
    if (path.endsWith("/colFields/field"))
      column = table.fields[Number(attribute(t, "x"))];
    if (path.endsWith("/dataFields/dataField"))
      value = table.fields[Number(attribute(t, "fld"))];
  });
  const definition = { row, column, value, aggregate: "sum" } as const;
  const rebuilt = pivotParts(
    checked,
    {
      source: table.name,
      sheetId: dest.id,
      revision: checked.revision,
      definition,
    },
    (s) =>
      s
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll('"', "&quot;"),
  );
  const expected = new Map(Object.entries(rebuilt.files));
  for (const [file, root] of entries)
    check(signature(parts, file, root) === signature(expected, file, root));
  check(
    JSON.stringify([...storedCells(dest)]) ===
      JSON.stringify([...storedCells(rebuilt.book.sheets[target])]),
  );
  return { definition, sourceSheetId: src.id, sheetId: dest.id, range };
}
