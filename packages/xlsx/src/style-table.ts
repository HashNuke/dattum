import {
  address,
  createSpreadsheet,
  storedCells,
  type Workbook,
  type Worksheet,
  type NumberFormatCode,
  type CellAppearance,
  type Layout,
} from "@dattam/core";
import { sheetNS } from "./xml.js";

function layoutXml(
  id: string,
  numeric: Set<number>,
  layout: Layout = [],
  columnStyles?: Map<number, number>,
) {
  let runs = 0;
  const widths = new Map<number, number>();
  const cols: string[] = [],
    merges: string[] = [];
  for (const entry of layout) {
    if (entry.sheetId !== id) continue;
    if (entry.kind === "width") {
      // Approximate the default font's maximum digit width by seven CSS pixels.
      widths.set(entry.column, Math.floor((entry.pixels * 256) / 7) / 256);
    } else {
      const end = address({
        row: entry.row + entry.rows - 1,
        column: entry.column + entry.columns - 1,
      });
      merges.push('<mergeCell ref="' + address(entry) + ":" + end + '"/>');
    }
  }
  // OOXML represents both width and default style in the same column spans.
  // Emit each column at most once and coalesce equal neighboring settings.
  const sorted = [
    ...new Set([...widths.keys(), ...(columnStyles?.keys() ?? [])]),
  ].sort((a, b) => a - b);
  for (let i = 0; i < sorted.length; i++) {
    const start = sorted[i],
      width = widths.get(start),
      style = columnStyles?.get(start);
    while (
      sorted[i + 1] === sorted[i] + 1 &&
      widths.get(sorted[i + 1]) === width &&
      columnStyles?.get(sorted[i + 1]) === style
    )
      i++;
    if (style !== undefined && numeric.has(style)) runs++;
    cols.push(
      '<col min="' +
        (start + 1) +
        '" max="' +
        (sorted[i] + 1) +
        '"' +
        (width === undefined ? "" : ' width="' + width + '" customWidth="1"') +
        (style === undefined ? "" : ' style="' + style + '"') +
        "/>",
    );
  }
  return {
    runs,
    cols: cols.length ? "<cols>" + cols.join("") + "</cols>" : "",
    merges: merges.length
      ? '<mergeCells count="' +
        merges.length +
        '">' +
        merges.join("") +
        "</mergeCells>"
      : "",
  };
}
function rgb(color: string) {
  return 'rgb="FF' + color.slice(1).toUpperCase() + '"';
}
function components() {
  // The checked appearance restricts names and sizes to the local allowlists.
  function sizes(s?: CellAppearance) {
    return (
      '<sz val="' +
      (s?.fontSize ?? 11) +
      '"/><name val="' +
      (s?.fontFamily ?? "Calibri") +
      '"/>'
    );
  }
  const fonts = ["<font>" + sizes() + "</font>"],
    fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
    ],
    borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>"];
  function intern(items: string[], xml: string) {
    const existing = items.indexOf(xml);
    if (existing !== -1) return existing;
    items.push(xml);
    return items.length - 1;
  }
  function xf(num: number, s?: CellAppearance) {
    const font =
      s?.bold ||
      s?.italic ||
      s?.underline ||
      s?.color ||
      s?.fontFamily ||
      s?.fontSize
        ? intern(
            fonts,
            "<font>" +
              (s.bold ? "<b/>" : "") +
              (s.italic ? "<i/>" : "") +
              (s.underline ? "<u/>" : "") +
              (s.color ? "<color " + rgb(s.color) + "/>" : "") +
              sizes(s) +
              "</font>",
          )
        : 0;
    const fill = s?.fill
      ? intern(
          fills,
          '<fill><patternFill patternType="solid"><fgColor ' +
            rgb(s.fill) +
            '/><bgColor indexed="64"/></patternFill></fill>',
        )
      : 0;
    const border = s?.border
      ? intern(
          borders,
          "<border>" +
            ["left", "right", "top", "bottom"]
              .map(
                (edge) =>
                  "<" +
                  edge +
                  ' style="thin"><color ' +
                  rgb(s.border!) +
                  "/></" +
                  edge +
                  ">",
              )
              .join("") +
            "<diagonal/></border>",
        )
      : 0;
    const align =
      s?.align || s?.wrap
        ? '<alignment horizontal="' +
          (s.align ?? "general") +
          '" wrapText="' +
          Number(!!s.wrap) +
          '"/>'
        : "";
    return (
      '<xf numFmtId="' +
      num +
      '" fontId="' +
      font +
      '" fillId="' +
      fill +
      '" borderId="' +
      border +
      '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' +
      align +
      "</xf>"
    );
  }
  function block(name: string, items: string[]) {
    return (
      "<" +
      name +
      ' count="' +
      items.length +
      '">' +
      items.join("") +
      "</" +
      name +
      ">"
    );
  }
  return {
    xf,
    block,
    xml: () =>
      block("fonts", fonts) + block("fills", fills) + block("borders", borders),
  };
}

// Encode both layers in one temporary integer per populated style position.
// The low four bits identify one of the nine supported numeric codes.
export function styleTable(book: Workbook) {
  const checked = createSpreadsheet({ workbook: book }).getWorkbook();
  const codes = new Map<NumberFormatCode, number>(),
    appearances = new Map<CellAppearance, number>();
  const sheets = new Map<string, Map<number, number>>();
  // Whole columns are defaults. Remember the order independently for each
  // layer so a later column format can mask part of an older finite rectangle.
  type Column = { code: number; appearance: number; packed: number };
  const defaults = new Map<string, Map<number, Column>>();
  const ranges = checked.formats ?? [];
  const finite: { order: number; id: number }[] = [];
  const combine = (old: number, id: number, numberLayer: boolean) =>
    numberLayer ? (old & ~15) | id : (old & 15) | (id << 4);
  let expanded = 0;
  for (const [order, r] of ranges.entries()) {
    const full = r.row === 0 && r.rows === 1048576;
    expanded += (full ? 1 : r.rows) * r.columns;
    if (expanded > 500000)
      throw Error("Formatted cell expansion limit exceeded");
    if (r.code && r.code !== "General" && !codes.has(r.code))
      codes.set(r.code, codes.size + 1);
    if (r.appearance && !appearances.has(r.appearance))
      appearances.set(r.appearance, appearances.size + 1);
    const id = r.code
      ? (codes.get(r.code) ?? 0)
      : r.appearance
        ? appearances.get(r.appearance)!
        : 0;
    if (!full) {
      finite.push({ order, id });
      continue;
    }
    const columns = defaults.get(r.sheetId) ?? new Map<number, Column>();
    defaults.set(r.sheetId, columns);
    for (let i = r.column; i < r.column + r.columns; i++) {
      const column = columns.get(i) ?? { code: -1, appearance: -1, packed: 0 };
      column[r.code ? "code" : "appearance"] = order;
      column.packed = combine(column.packed, id, !!r.code);
      columns.set(i, column);
    }
  }
  for (const { order, id } of finite) {
    const r = ranges[order],
      columns = defaults.get(r.sheetId);
    const cells = sheets.get(r.sheetId) ?? new Map<number, number>();
    sheets.set(r.sheetId, cells);
    for (let row = r.row; row < r.row + r.rows; row++)
      for (let col = r.column; col < r.column + r.columns; col++) {
        const base = columns?.get(col);
        if (base && base[r.code ? "code" : "appearance"] > order) continue;
        const key = row * 16384 + col;
        const inherited = base?.packed ?? 0;
        const packed = combine(cells.get(key) ?? inherited, id, !!r.code);
        // Keep zero for a deliberate General or visual reset inside a column.
        if (packed !== inherited) cells.set(key, packed);
        else cells.delete(key);
      }
  }
  const formats: string[] = [];
  for (const [code, id] of codes)
    formats.push(
      '<numFmt numFmtId="' +
        (id + 163) +
        '" formatCode="' +
        code.replaceAll('"', "&quot;") +
        '"/>',
    );
  const styles = components(),
    visual = [...appearances.keys()],
    ids = new Map<number, number>([[0, 0]]),
    xfs = [styles.xf(0)];
  const numeric = new Set<number>();
  function styleId(packed: number) {
    if (!ids.has(packed)) {
      const code = packed & 15;
      ids.set(packed, xfs.length);
      if (code) numeric.add(xfs.length);
      xfs.push(styles.xf(code ? code + 163 : 0, visual[(packed >> 4) - 1]));
    }
    return ids.get(packed)!;
  }
  const columns = new Map<string, Map<number, number>>();
  for (const [sheetId, entries] of defaults) {
    const list = new Map<number, number>();
    for (const [index, entry] of entries)
      if (entry.packed) list.set(index, styleId(entry.packed));
    columns.set(sheetId, list);
  }
  // The reader spends one run per emitted numeric column span (widths
  // can split it), in addition to finite exceptions. Bound the total here.
  const layouts = new Map<string, ReturnType<typeof layoutXml>>();
  let count = 0;
  for (const sheet of checked.sheets) {
    const layout = layoutXml(
      sheet.id,
      numeric,
      checked.layout,
      columns.get(sheet.id),
    );
    count += layout.runs;
    if (count > 1024) throw Error("Formatted column run limit exceeded");
    layouts.set(sheet.id, layout);
  }
  for (const cells of sheets.values()) {
    for (const [key, packed] of cells)
      if (cells.get(key - 16384) !== packed && ++count > 1024)
        throw Error("Formatted column run limit exceeded");
    for (const [key, packed] of cells) cells.set(key, styleId(packed));
  }
  const xml =
    '<styleSheet xmlns="' +
    sheetNS +
    '">' +
    (formats.length ? styles.block("numFmts", formats) : "") +
    styles.xml() +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    styles.block("cellXfs", xfs) +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  return {
    xml,
    sheets,
    columns,
    layouts,
    tables: checked.tables,
  };
}
export function* outputCells(sheet: Worksheet, styles?: Map<number, number>) {
  if (!styles?.size) {
    yield* storedCells(sheet);
    return;
  }
  const sorted = [...styles.keys()].sort((a, b) => a - b);
  function blank(key: number) {
    return {
      row: Math.floor(key / 16384),
      column: key % 16384,
      value: undefined,
    };
  }
  let i = 0;
  for (const c of storedCells(sheet)) {
    const key = c.row * 16384 + c.column;
    while (i < sorted.length && sorted[i] < key) yield blank(sorted[i++]);
    if (sorted[i] === key) i++;
    yield c;
  }
  while (i < sorted.length) yield blank(sorted[i++]);
}
