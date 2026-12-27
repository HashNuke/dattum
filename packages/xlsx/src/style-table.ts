import {
  address,
  restoreWorkbook,
  storedCells,
  type Workbook,
  type Worksheet,
  type NumberFormatCode,
  type CellAppearance,
  type Layout,
} from "@dattum/core";
import type { Vocabulary } from "./vocabulary.js";
import { XlsxError } from "./job.js";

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
function components(dialect: Vocabulary["dialect"]) {
  // Strict uses leading and trailing edges. Our one-color outline sets both
  // symmetrically, so it remains identical in either text direction.
  const sides =
    dialect === "strict"
      ? ["start", "end", "top", "bottom"]
      : ["left", "right", "top", "bottom"];
  // The SDK validates a stricter sequence than the ECMA font choice.
  // Keep the size before color even when either is the only customization.
  // Family and point size have already passed the appearance allowlists.
  function fontRecord(s?: CellAppearance) {
    return (
      "<font>" +
      (s?.bold ? "<b/>" : "") +
      (s?.italic ? "<i/>" : "") +
      (s?.underline ? "<u/>" : "") +
      '<sz val="' +
      (s?.fontSize ?? 11) +
      '"/>' +
      (s?.color ? "<color " + rgb(s.color) + "/>" : "") +
      '<name val="' +
      (s?.fontFamily ?? "Calibri") +
      '"/></font>'
    );
  }
  const fonts = [fontRecord()],
    fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
    ],
    borders = [
      "<border>" +
        sides.map((edge) => "<" + edge + "/>").join("") +
        "<diagonal/></border>",
    ];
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
        ? intern(fonts, fontRecord(s))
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
            sides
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
export function styleTable(book: Workbook, { sheetNS, dialect }: Vocabulary) {
  let checked: Workbook;
  try {
    checked = restoreWorkbook(book);
  } catch (error) {
    // Validation errors can refer to fields on an undisclosed worksheet.
    throw new XlsxError(
      "invalid",
      error instanceof Error &&
        book.sheets.every(
          (s) => s.visibility === undefined || s.visibility === "visible",
        )
        ? error.message
        : "Invalid formatted workbook or table definition.",
    );
  }
  const codes = new Map<NumberFormatCode, number>(),
    appearances = new Map<CellAppearance, number>();
  const sheets = new Map<string, Map<number, number>>();
  // OOXML gives a row style priority over a column style, but a Dattum
  // patch replaces only its own layer. Keep each layer's last write order
  // until we can resolve the intersections and finite exceptions.
  type AxisStyle = { code: number; appearance: number; packed: number };
  const columnDefaults = new Map<string, Map<number, AxisStyle>>();
  const rowDefaults = new Map<string, Map<number, AxisStyle>>();
  const ranges = checked.formats ?? [];
  const finite: { order: number; id: number }[] = [];
  const combine = (old: number, id: number, numberLayer: boolean) =>
    numberLayer ? (old & ~15) | id : (old & 15) | (id << 4);
  let expanded = 0;
  for (const [order, r] of ranges.entries()) {
    const fullColumn = r.rows === 1048576;
    const fullRow = r.columns === 16384;
    expanded += fullColumn ? r.columns : fullRow ? r.rows : r.rows * r.columns;
    if (expanded > 500000)
      throw new XlsxError("limit", "Formatted cell expansion limit exceeded");
    if (r.code && r.code !== "General" && !codes.has(r.code))
      codes.set(r.code, codes.size + 1);
    if (r.appearance && !appearances.has(r.appearance))
      appearances.set(r.appearance, appearances.size + 1);
    const id = r.code
      ? (codes.get(r.code) ?? 0)
      : r.appearance
        ? appearances.get(r.appearance)!
        : 0;
    if (!fullColumn && !fullRow) {
      finite.push({ order, id });
      continue;
    }
    const defaults = fullColumn ? columnDefaults : rowDefaults;
    const entries = defaults.get(r.sheetId) ?? new Map<number, AxisStyle>();
    defaults.set(r.sheetId, entries);
    const start = fullColumn ? r.column : r.row;
    const end = start + (fullColumn ? r.columns : r.rows);
    for (let i = start; i < end; i++) {
      const entry = entries.get(i) ?? { code: -1, appearance: -1, packed: 0 };
      entry[r.code ? "code" : "appearance"] = order;
      entry.packed = combine(entry.packed, id, !!r.code);
      entries.set(i, entry);
    }
  }
  for (const [sheetId, rows] of rowDefaults) {
    const columns = columnDefaults.get(sheetId);
    if (!columns) continue;
    expanded += rows.size * columns.size;
    if (expanded > 500000)
      throw new XlsxError(
        "limit",
        "Formatted row and column intersection limit exceeded",
      );
    const cells = new Map<number, number>();
    sheets.set(sheetId, cells);
    for (const [row, y] of rows)
      for (const [column, x] of columns) {
        const number = x.code > y.code ? x : y;
        const visual = x.appearance > y.appearance ? x : y;
        const packed = combine(visual.packed, number.packed & 15, true);
        // Emit a blank override only when row precedence loses information.
        if (packed !== y.packed) cells.set(row * 16384 + column, packed);
      }
  }
  for (const { order, id } of finite) {
    const r = ranges[order],
      columns = columnDefaults.get(r.sheetId),
      rows = rowDefaults.get(r.sheetId);
    const cells = sheets.get(r.sheetId) ?? new Map<number, number>();
    sheets.set(r.sheetId, cells);
    const layer = r.code ? "code" : "appearance";
    for (let row = r.row; row < r.row + r.rows; row++) {
      const y = rows?.get(row);
      if (y && y[layer] > order) continue;
      for (let col = r.column; col < r.column + r.columns; col++) {
        const x = columns?.get(col);
        if (x && x[layer] > order) continue;
        const key = row * 16384 + col;
        const inherited = y?.packed ?? x?.packed ?? 0;
        const packed = combine(cells.get(key) ?? inherited, id, !!r.code);
        // Keep zero for a deliberate General or visual reset inside a band.
        if (packed !== inherited) cells.set(key, packed);
        else cells.delete(key);
      }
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
  const styles = components(dialect),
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
  for (const [sheetId, entries] of columnDefaults) {
    const list = new Map<number, number>();
    for (const [index, entry] of entries)
      if (entry.packed) list.set(index, styleId(entry.packed));
    columns.set(sheetId, list);
  }
  // Budget the same sparse runs the reader can represent. Adjacent row
  // defaults may coalesce. A width may split a numeric column span.
  const layouts = new Map<string, ReturnType<typeof layoutXml>>();
  const rows = new Map<string, Map<number, number>>();
  let count = 0;
  function charge(runs = 1) {
    count += runs;
    if (count > 1024)
      throw new XlsxError(
        "limit",
        "Formatted row or column run limit exceeded",
      );
  }
  for (const sheet of checked.sheets) {
    const layout = layoutXml(
      sheet.id,
      numeric,
      checked.layout,
      columns.get(sheet.id),
    );
    charge(layout.runs);
    layouts.set(sheet.id, layout);
    const entries = rowDefaults.get(sheet.id);
    if (!entries) continue;
    const list = new Map<number, number>();
    for (const [row, entry] of entries) {
      if (
        (layout.runs || entry.packed & 15) &&
        entries.get(row - 1)?.packed !== entry.packed
      )
        charge();
      list.set(row, styleId(entry.packed));
    }
    rows.set(sheet.id, list);
  }
  for (const [id, cells] of sheets) {
    const y = rowDefaults.get(id);
    for (const [key, packed] of cells) {
      const row = Math.floor(key / 16384);
      // A repeated explicit style may be redundant on one row but a
      // genuine exception on the next. Count the new run conservatively.
      if (
        cells.get(key - 16384) !== packed ||
        y?.get(row)?.packed !== y?.get(row - 1)?.packed
      )
        charge();
    }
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
    rows,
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
