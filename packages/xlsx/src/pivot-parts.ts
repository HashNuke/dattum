import {
  address,
  buildPivot,
  createSpreadsheet,
  createWorkbook,
  createTableSource,
  type PivotDefinition,
  type Workbook,
} from "@dattam/core";
import { strToU8 } from "fflate";
import { sheetNS, pkgNS, relNS } from "./xml.js";

/** Rebuild one unfiltered sum from a local named table into an empty worksheet. */
export type PivotExport = Readonly<{
  /** Source table name. */
  source: string;
  /** Destination sheet ID. */
  sheetId: string;
  /** Workbook revision associated with the report. */
  revision: number;
  /** Two text dimensions and a numeric measure. */
  definition: PivotDefinition;
}>;
function link(type: string, target: string) {
  return (
    '<Relationship Id="pivot" Type="' +
    relNS +
    "/" +
    type +
    '" Target="' +
    target +
    '"/>'
  );
}
function unsupported(): never {
  throw Error("Unsupported pivot source or layout");
}
function label(s: string, escape: (s: string) => string) {
  if (!s.trim() || s.length > 255 || /_x[0-9a-f]{4}_|[\r\n\t]/i.test(s))
    unsupported();
  return escape(s);
}
// Index records by the same dictionaries used for row and column items.
export function pivotParts(
  book: Workbook,
  spec: PivotExport,
  escape: (s: string) => string,
) {
  if (spec.revision !== book.revision) throw Error("Stale pivot revision");
  const d = spec.definition;
  if (d.filter || d.aggregate !== "sum") unsupported();
  const index = book.sheets.findIndex((s) => s.id === spec.sheetId);
  const dest = book.sheets[index];
  if (
    !dest ||
    Object.keys(dest.blocks).length ||
    [
      ...(book.layout ?? []),
      ...(book.formats ?? []),
      ...(book.tables ?? []),
    ].some((x) => x.sheetId === dest.id)
  )
    throw Error("Pivot requires an empty destination");
  const binding = book.tables?.find((t) => t.name === spec.source);
  if (!binding || (binding.rows - 1) * binding.columns > 50000) unsupported();
  const source = createTableSource(
    createSpreadsheet({ workbook: book }),
    spec.source,
  );
  const input = (() => {
    try {
      return source.read();
    } finally {
      source.dispose();
    }
  })();
  const { table: t, records } = input;
  const report = buildPivot(input, d);
  const row = t.fields.indexOf(d.row),
    col = t.fields.indexOf(d.column),
    measure = t.fields.indexOf(d.value);
  const columns = t.fields.map((name, i) => {
    const unique = [...new Set(records.map((r) => r.values[i]))];
    const text = typeof unique[0] === "string";
    if ((text && i === measure) || (!text && (i === row || i === col)))
      unsupported();
    if (
      !unique.length ||
      unique.some((v) => (text ? typeof v !== "string" : !Number.isFinite(v)))
    )
      unsupported();
    unique.sort((a, b) => (a === b ? 0 : a! < b! ? -1 : 1));
    const values = unique
      .map((v) =>
        typeof v === "string"
          ? '<s v="' + label(v, escape) + '"/>'
          : '<n v="' + v + '"/>',
      )
      .join("");
    if (
      text &&
      new Set(unique.map((s) => String(s).toUpperCase())).size !== unique.length
    )
      unsupported();
    const flags = text
      ? ""
      : ' containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="' +
        unique[0] +
        '" maxValue="' +
        unique.at(-1) +
        '"';
    const axis = i === row ? "axisRow" : i === col ? "axisCol" : "";
    return {
      lookup: new Map(unique.map((v, j) => [v, j])),
      cache:
        '<cacheField name="' +
        label(name, escape) +
        '"><sharedItems count="' +
        unique.length +
        '"' +
        flags +
        ">" +
        values +
        "</sharedItems></cacheField>",
      field: axis
        ? '<pivotField axis="' +
          axis +
          '" compact="0" showAll="0" defaultSubtotal="0"><items count="' +
          unique.length +
          '">' +
          unique.map((_, j) => '<item x="' + j + '"/>').join("") +
          "</items></pivotField>"
        : '<pivotField compact="0" showAll="0"' +
          (i === measure ? ' dataField="1"' : "") +
          "/>",
    };
  });
  const caption = "Sum - " + d.value;
  const rows = [
    [caption, d.column],
    [d.row, ...report.columns, "Total Result"],
    ...report.rows.map((r) => [
      r.key,
      ...r.cells.map((c) => (c.ids.length ? c.value : undefined)),
      r.total.value,
    ]),
    ["Total Result", ...report.totals.map((c) => c.value), report.total.value],
  ];
  const cells = rows.flatMap((r, row) =>
    r.flatMap((value, column) =>
      value === undefined ? [] : [{ value, row, column }],
    ),
  );
  const output = createWorkbook([{ id: dest.id, name: dest.name, cells }])
    .sheets[0];
  const sheets = book.sheets.slice();
  sheets[index] = output;
  const ref =
    address(t) +
    ":" +
    address({ row: t.row + t.rows - 1, column: t.column + t.columns - 1 });
  const sheet = book.sheets.find((s) => s.id === t.sheetId)!;
  const files: Record<string, Uint8Array> = {};
  let types = "";
  function part(kind: string, path: string, xml: string) {
    files["xl/" + path] = strToU8(xml);
    types +=
      '<Override PartName="/xl/' +
      path +
      '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' +
      kind +
      '+xml"/>';
  }
  function rel(path: string, type: string, target: string) {
    files["xl/" + path + ".rels"] = strToU8(
      '<Relationships xmlns="' +
        pkgNS +
        '">' +
        link(type, target) +
        "</Relationships>",
    );
  }
  const ns = ' xmlns="' + sheetNS + '" xmlns:r="' + relNS + '"';
  part(
    "pivotCacheRecords",
    "pivotCache/pivotCacheRecords1.xml",
    "<pivotCacheRecords" +
      ns +
      ' count="' +
      records.length +
      '">' +
      records
        .map(
          (r) =>
            "<r>" +
            r.values
              .map((v, i) => '<x v="' + columns[i].lookup.get(v) + '"/>')
              .join("") +
            "</r>",
        )
        .join("") +
      "</pivotCacheRecords>",
  );
  part(
    "pivotCacheDefinition",
    "pivotCache/pivotCacheDefinition1.xml",
    "<pivotCacheDefinition" +
      ns +
      ' r:id="pivot" recordCount="' +
      records.length +
      '" createdVersion="3"><cacheSource type="worksheet"><worksheetSource ref="' +
      ref +
      '" sheet="' +
      label(sheet.name, escape) +
      '"/></cacheSource><cacheFields count="' +
      t.columns +
      '">' +
      columns.map((c) => c.cache).join("") +
      "</cacheFields></pivotCacheDefinition>",
  );
  function axis(kind: "row" | "col", i: number) {
    const size = columns[i].lookup.size;
    return (
      "<" +
      kind +
      'Fields count="1"><field x="' +
      i +
      '"/></' +
      kind +
      "Fields><" +
      kind +
      'Items count="' +
      (size + 1) +
      '">' +
      Array.from({ length: size }, (_, j) => '<i><x v="' + j + '"/></i>').join(
        "",
      ) +
      '<i t="grand"><x/></i></' +
      kind +
      "Items>"
    );
  }
  part(
    "pivotTable",
    "pivotTables/pivotTable1.xml",
    "<pivotTableDefinition" +
      ns +
      ' name="DattamPivot" cacheId="1" dataCaption="Values"><location ref="A1:' +
      address({ row: output.rows - 1, column: output.columns - 1 }) +
      '" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="' +
      t.columns +
      '">' +
      columns.map((c) => c.field).join("") +
      "</pivotFields>" +
      axis("row", row) +
      axis("col", col) +
      '<dataFields count="1"><dataField name="' +
      label(caption, escape) +
      '" fld="' +
      measure +
      '" subtotal="sum"/></dataFields></pivotTableDefinition>',
  );
  rel(
    "worksheets/_rels/sheet" + (index + 1) + ".xml",
    "pivotTable",
    "../pivotTables/pivotTable1.xml",
  );
  rel(
    "pivotTables/_rels/pivotTable1.xml",
    "pivotCacheDefinition",
    "../pivotCache/pivotCacheDefinition1.xml",
  );
  rel(
    "pivotCache/_rels/pivotCacheDefinition1.xml",
    "pivotCacheRecords",
    "pivotCacheRecords1.xml",
  );
  return {
    book: { ...book, sheets },
    files,
    types,
    link: link("pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml"),
    cache: '<pivotCaches><pivotCache cacheId="1" r:id="pivot"/></pivotCaches>',
  };
}
