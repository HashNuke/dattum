import {
  createWorkbook,
  storedCells,
  type Workbook,
  type Worksheet,
  type NumberFormatCode,
} from "@dattam/core";
import { sheetNS } from "./xml.js";

// XLSX needs explicit blank cell records. Bound expansion before allocating them,
// including overlaps, and ensure the result fits our reader's range budget.
export function styleTable(book: Workbook) {
  if (book.layout?.length) throw Error("Cannot export layout yet");
  const checked = createWorkbook(
    book.sheets.map(({ id, name }) => ({ id, name })),
    book.dateSystem,
    book.formats,
  );
  const codes = new Map<NumberFormatCode, number>();
  const sheets = new Map<string, Map<number, number>>();
  let expanded = 0;
  for (const r of checked.formats ?? []) {
    if (r.code === undefined) throw Error("Cannot export cell appearance yet");
    expanded += r.rows * r.columns;
    if (expanded > 500000)
      throw Error("Formatted cell expansion limit exceeded");
    const cells = sheets.get(r.sheetId) ?? new Map<number, number>();
    sheets.set(r.sheetId, cells);
    if (r.code !== "General" && !codes.has(r.code))
      codes.set(r.code, codes.size + 1);
    const id = codes.get(r.code);
    for (let row = r.row; row < r.row + r.rows; row++)
      for (let col = r.column; col < r.column + r.columns; col++) {
        const key = row * 16384 + col;
        if (id) cells.set(key, id);
        else cells.delete(key);
      }
  }
  let count = 0;
  for (const cells of sheets.values())
    for (const [key, id] of cells)
      if (cells.get(key - 16384) !== id && ++count > 1024)
        throw Error("Formatted column run limit exceeded");
  const formats: string[] = [],
    xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  for (const [code, id] of codes) {
    const num = id + 163;
    formats.push(
      '<numFmt numFmtId="' +
        num +
        '" formatCode="' +
        code.replaceAll('"', "&quot;") +
        '"/>',
    );
    xfs.push(
      '<xf numFmtId="' +
        num +
        '" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    );
  }
  const xml =
    '<styleSheet xmlns="' +
    sheetNS +
    '">' +
    (formats.length
      ? '<numFmts count="' +
        formats.length +
        '">' +
        formats.join("") +
        "</numFmts>"
      : "") +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="' +
    xfs.length +
    '">' +
    xfs.join("") +
    "</cellXfs>" +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  return { xml, sheets };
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
