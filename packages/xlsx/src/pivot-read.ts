import { pivotSourceCellLimit } from "./limit.js";
import type { ImportedPivot } from "./pivot-types.js";
import {
  restoreWorkbook,
  withImportedTable,
  createWorkbook,
  parseAddress,
  storedCells,
  type Workbook,
} from "@dattum/core";
import type { Vocabulary } from "./vocabulary.js";
import type { XlsxObservedPart as PartLink } from "./part-types.js";
import type { openPackage } from "./opc.js";
import { pivotParts } from "./pivot-parts.js";
import { scan, attribute, type Parts } from "./xml.js";

function check(ok: unknown): asserts ok {
  if (!ok) throw Error("Unsupported pivot");
}
// Paths in the fresh verification package only. Input paths are resolved
// by the package graph, including both owners of the cache definition.
const entries = [
  ["xl/pivotCache/pivotCacheDefinition1.xml", "pivotCacheDefinition"],
  ["xl/pivotTables/pivotTable1.xml", "pivotTableDefinition"],
  ["xl/pivotCache/pivotCacheRecords1.xml", "pivotCacheRecords"],
] as const;
// Compare typed dictionaries, record indexes and item order against an independent
// recomputation from the cells. Ignore only known presentation differences in Calc.
function signature(
  parts: Parts,
  file: string,
  root: string,
  { sheetNS, relNS }: Vocabulary,
) {
  const tokens: string[] = [];
  scan(parts, file, sheetNS, root, (path, tag) => {
    check(tokens.length < 200000);
    if (path === "pivotTableDefinition/pivotTableStyleInfo") return;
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
/** Resolve one local worksheet report. The worksheet, workbook and report
 * must form a single graph with one definition and one set of records. */
export function readPivot(
  parts: Parts,
  book: Workbook,
  files: string[],
  pkg: ReturnType<typeof openPackage>,
  observed: PartLink[],
  supportedFormulas: boolean,
): ImportedPivot {
  const { profile, workbook: main } = pkg;
  const { sheetNS, relNS } = profile;
  const links: PartLink[] = [];
  const roots = new Map<string, string>();
  const kinds = ["pivotCacheDefinition", "pivotTable", "pivotCacheRecords"];
  for (const group of pkg.links.values())
    for (const link of group.values()) {
      if (!link.type.includes("/pivot")) continue;
      links.push(link);
      const index = kinds.findIndex((k) => link.type === relNS + "/" + k);
      if (index !== -1) roots.set(link.path, entries[index][1]);
    }
  // Check every distinct recognized part, including a second definition
  // or report. Unsupported graphs need no retained record signatures.
  const input = new Map<string, string>();
  for (const [file, root] of roots) {
    if (roots.size === 3 && links.length === 4)
      input.set(file, signature(parts, file, root, profile));
    else scan(parts, file, sheetNS, root, () => {});
  }
  check(input.size === 3);
  function related(owner: string, kind: string) {
    const hits = links.filter(
      (link) => link.owner === owner && link.type === relNS + "/" + kind,
    );
    check(hits.length === 1);
    return hits[0];
  }
  const definitionLink = related(main.path, "pivotCacheDefinition");
  const reports = links.filter((x) => x.type === relNS + "/pivotTable");
  check(reports.length === 1);
  const report = reports[0].path;
  const target = files.indexOf(reports[0].owner);
  const cache = definitionLink.path;
  const recordsLink = related(cache, "pivotCacheRecords");
  const paths = [cache, report, recordsLink.path];
  const reportCache = related(report, "pivotCacheDefinition");
  check(target >= 0 && reportCache.path === cache);
  for (const [name, type] of pkg.types)
    if (type.toLowerCase().includes(".pivot")) check(paths.includes(name));
  function relId(tag: Parameters<typeof attribute>[0]) {
    return Object.values(tag.attributes).find(
      (a) => a.uri === relNS && a.local === "id",
    )?.value;
  }
  let count = 0;
  scan(parts, main.path, sheetNS, "workbook", (path, t) => {
    if (path !== "workbook/pivotCaches/pivotCache") return;
    check(
      ++count === 1 &&
        attribute(t, "cacheId") === "1" &&
        relId(t) === definitionLink.id,
    );
  });
  check(count === 1);
  let range = "",
    sheet = "";
  scan(parts, cache, sheetNS, "pivotCacheDefinition", (path, t) => {
    if (path === "pivotCacheDefinition") check(relId(t) === recordsLink.id);
    if (path === "pivotCacheDefinition/cacheSource/worksheetSource") {
      sheet = attribute(t, "sheet");
      range = attribute(t, "ref");
    }
  });
  observed.push(definitionLink, reports[0], reportCache, recordsLink);
  check(supportedFormulas);
  const src = book.sheets.find((s) => s.name === sheet),
    dest = book.sheets[target];
  // Rebuilding a report replaces its destination with an empty worksheet
  // and reads every source field. Keep hidden endpoints as stored cells.
  check(src && src !== dest && !src.visibility && !dest.visibility);
  const [a, b] = range.split(":").map(parseAddress);
  const rows = b.row - a.row + 1,
    columns = b.column - a.column + 1;
  check(
    rows > 1 && columns > 2 && (rows - 1) * columns <= pivotSourceCellLimit,
  );
  const sheets = book.sheets.slice();
  sheets[target] = createWorkbook([{ id: dest.id, name: dest.name }]).sheets[0];
  // Verify a fresh result without changing the imported report or its
  // revision. A synthetic source belongs only to this verification copy.
  let checked = restoreWorkbook({
    ...book,
    sheets,
    formats: book.formats?.filter((f) => f.sheetId !== dest.id),
  });
  const match = checked.tables?.find(
    (t) =>
      t.sheetId === src.id &&
      t.row === a.row &&
      t.column === a.column &&
      t.rows === rows &&
      t.columns === columns,
  );
  if (!match)
    checked = withImportedTable(checked, {
      ...a,
      name: "PivotSource",
      sheetId: src.id,
      rows,
      columns,
    });

  const table = match ?? checked.tables!.at(-1)!;
  let row = "",
    column = "",
    value = "";
  scan(parts, report, sheetNS, "pivotTableDefinition", (path, t) => {
    if (path === "pivotTableDefinition")
      check(["0", "false"].includes(t.attributes.dataOnRows?.value ?? "0"));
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
    profile,
  );
  const expected = new Map(Object.entries(rebuilt.files));
  entries.forEach(([file, root], i) =>
    check(input.get(paths[i]) === signature(expected, file, root, profile)),
  );
  check(
    JSON.stringify([...storedCells(dest)]) ===
      JSON.stringify([...storedCells(rebuilt.book.sheets[target])]),
  );
  return { definition, sourceSheetId: src.id, sheetId: dest.id, range };
}
