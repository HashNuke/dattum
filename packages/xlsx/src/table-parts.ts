import {
  address,
  createSpreadsheet,
  parseAddress,
  readStoredCell,
  type Workbook,
  type WorkbookTable,
} from "@dattam/core";
import { strToU8 } from "fflate";
import {
  attribute,
  pkgNS,
  relationships,
  relNS,
  scan,
  sheetNS,
  type Parts,
} from "./xml.js";
const type = relNS + "/table";
export const tableMime =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
function product(name: string, left: string, right: string) {
  return (
    name +
    "[[#This Row],[" +
    left +
    "]]*" +
    name +
    "[[#This Row],[" +
    right +
    "]]"
  );
}
export function tableParts(
  tables: readonly WorkbookTable[],
  sheetId: string,
  escape: (s: string) => string,
) {
  const links: string[] = [],
    refs: string[] = [],
    files: Record<string, Uint8Array> = {};
  let types = "";
  for (const [index, t] of tables.entries()) {
    if (t.sheetId !== sheetId) continue;
    const n = index + 1,
      id = "table" + n,
      path = "tables/table" + n + ".xml";
    const ref =
      address(t) +
      ":" +
      address({ row: t.row + t.rows - 1, column: t.column + t.columns - 1 });
    // XML escaped names and structured-reference syntax have separate escaping rules.
    if ([t.name, ...t.fields].some((f) => /_x[0-9a-f]{4}_|[\r\n\t]/i.test(f)))
      throw Error("Unsupported table name escape");
    const columns = t.fields.map((field, i) => {
      const calculated =
        t.product?.field === field
          ? "<calculatedColumnFormula>" +
            escape(product(t.name, t.product.left, t.product.right)) +
            "</calculatedColumnFormula>"
          : "";
      return (
        '<tableColumn id="' +
        (i + 1) +
        '" name="' +
        escape(field) +
        '">' +
        calculated +
        "</tableColumn>"
      );
    });
    const xml =
      '<table xmlns="' +
      sheetNS +
      '" id="' +
      n +
      '" name="' +
      t.name +
      '" displayName="' +
      t.name +
      '" ref="' +
      ref +
      '" totalsRowShown="0"><autoFilter ref="' +
      ref +
      '"/><tableColumns count="' +
      columns.length +
      '">' +
      columns.join("") +
      "</tableColumns></table>";
    files["xl/" + path] = strToU8(xml);
    refs.push('<tablePart r:id="' + id + '"/>');
    links.push(
      '<Relationship Id="' +
        id +
        '" Type="' +
        type +
        '" Target="../' +
        path +
        '"/>',
    );
    types +=
      '<Override PartName="/xl/' + path + '" ContentType="' + tableMime + '"/>';
  }
  return {
    types,
    files,
    refs: refs.length
      ? '<tableParts count="' +
        refs.length +
        '">' +
        refs.join("") +
        "</tableParts>"
      : "",
    links,
    rels:
      '<Relationships xmlns="' +
      pkgNS +
      '">' +
      links.join("") +
      "</Relationships>",
  };
}
export function readTables(
  book: Workbook,
  parts: Parts,
  targets: Map<string, string[]>,
  blocked: Set<string>,
  content: Set<string>,
) {
  const editor = createSpreadsheet({ workbook: book });
  const seen = new Set<string>(),
    ids = new Set<string>();
  for (const [sheetId, paths] of targets)
    for (const path of paths) {
      blocked.add(
        "Imported tables require the original package for preservation.",
      );
      if (
        !parts.has(path) ||
        seen.has(path) ||
        !content.has(path) ||
        seen.size >= 32
      )
        throw Error("Invalid table part");
      seen.add(path);
      let name = "",
        ref = "",
        unsupported = false,
        formula: string | undefined,
        count = 0;
      const fields: string[] = [];
      const columnIds = new Set<string>();
      scan(
        parts,
        path,
        sheetNS,
        "table",
        (node, tag) => {
          if (node === "table") {
            const id = attribute(tag, "id");
            if (
              !/^[1-9]\d*$/.test(id) ||
              Number(id) > 4294967295 ||
              ids.has(id)
            )
              throw Error("Duplicate table ID");
            ids.add(id);
            name = attribute(tag, "displayName");
            ref = attribute(tag, "ref");
            if (
              (tag.attributes.name?.value ?? name) !== name ||
              (tag.attributes.tableType?.value ?? "worksheet") !==
                "worksheet" ||
              (tag.attributes.headerRowCount?.value ?? "1") !== "1" ||
              (tag.attributes.totalsRowCount?.value ?? "0") !== "0"
            )
              unsupported = true;
          } else if (node === "table/tableColumns")
            count = Number(attribute(tag, "count"));
          else if (node === "table/tableColumns/tableColumn") {
            if (fields.length >= 256) throw Error("Too many table columns");
            if (formula !== undefined) unsupported = true;
            const id = attribute(tag, "id");
            if (
              !/^[1-9]\d*$/.test(id) ||
              Number(id) > 4294967295 ||
              columnIds.has(id)
            )
              unsupported = true;
            columnIds.add(id);
            fields.push(attribute(tag, "name"));
          } else if (
            node === "table/tableColumns/tableColumn/calculatedColumnFormula"
          ) {
            if (
              formula !== undefined ||
              !["false", "0"].includes(tag.attributes.array?.value ?? "0")
            )
              unsupported = true;
          } else if (
            node !== "table/autoFilter" &&
            node !== "table/tableStyleInfo"
          )
            unsupported = true;
        },
        (node, text) => {
          if (node === "table/tableColumns/tableColumn/calculatedColumnFormula")
            formula = text;
        },
      );
      try {
        if (unsupported || ref.split(":").length !== 2) throw Error();
        const [start, end] = ref.split(":").map(parseAddress);
        const rows = end.row - start.row + 1,
          columns = end.column - start.column + 1;
        const sheet = book.sheets.find((s) => s.id === sheetId)!;
        if (
          count !== columns ||
          fields.length !== columns ||
          fields.some(
            (f, i) =>
              f !==
              readStoredCell(sheet, {
                row: start.row,
                column: start.column + i,
              }),
          )
        )
          throw Error();
        let descriptor;
        if (formula !== undefined) {
          const match =
            /^\w+\[\[#This Row\],\[([^\]]+)\]\]\*\w+\[\[#This Row\],\[([^\]]+)\]\]$/.exec(
              formula,
            );
          if (!match || product(name, match[1], match[2]) !== formula)
            throw Error();
          descriptor = {
            field: fields[columns - 1],
            left: match[1],
            right: match[2],
          };
          // Never backfill missing formula cells on import.
          for (let row = start.row + 1; row <= end.row; row++) {
            const cell = readStoredCell(sheet, { row, column: end.column });
            if (typeof cell !== "object" || !("formula" in cell)) throw Error();
          }
        }
        editor.defineTable(editor.getChangeRevision(), {
          ...start,
          sheetId,
          columns,
          rows,
          name,
          product: descriptor,
        });
      } catch {
        blocked.add("Unsupported table definition. Table binding omitted.");
      }
    }
  // Validation used temporary commands. Reopen the original cells at revision zero
  // so imported caches retain their initial status until the first local edit.
  const tables = editor
    .getWorkbook()
    .tables?.map((t) => ({
      ...t,
      ids: t.ids.map((_, i) => t.name + ":0:" + (t.row + 1 + i)),
    }));
  return tables?.length
    ? createSpreadsheet({ workbook: { ...book, tables } }).getWorkbook()
    : book;
}
export function tableTargets(parts: Parts, file: string, refs: string[]) {
  if (!refs.length) return [];
  const links = relationships(
    parts,
    file.replace("worksheets/", "worksheets/_rels/") + ".rels",
  );
  return refs.map((id) => {
    const link = links.get(id);
    if (
      !link ||
      link.type !== type ||
      !/^(?:\.\.\/|\/xl\/)tables\/[^/]+\.xml$/.test(link.target)
    )
      throw Error("Invalid table relationship");
    return "xl/tables/" + link.target.split("/").at(-1);
  });
}
