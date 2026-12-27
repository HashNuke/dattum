import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { importXlsx } from "@dattum/xlsx";
import type { preparePreservedXlsx } from "@dattum/xlsx/preserve";

export type PreservationCodec = {
  importXlsx: typeof importXlsx;
  preparePreservedXlsx: typeof preparePreservedXlsx;
};
export type CopyWorkload = "values" | "formulas";
export type CopyPhase = "opening" | "first" | "last";

const sheet = "xl/worksheets/sheet1.xml",
  book = "xl/workbook.xml",
  strings = "xl/sharedStrings.xml";
const epoch = new Date(2000, 0, 1);

/** Extend the hand-authored Orders control independently of the Dattum writer.
 * Generate exactly four stored cells in each 52-column row. A formula run
 * starts with a numeric result per row. Its edited output must contain none. */
function worksheet(rows: number, kind: CopyWorkload, changed?: number) {
  const xml = [
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>',
  ];
  for (let i = 1; i <= rows; i++) {
    const input = i === changed ? -7 : i;
    const formula = kind === "formulas" ? "<f>B" + i + "*3</f>" : "";
    const saved =
      formula && changed !== undefined ? "" : "<v>" + i * 3 + "</v>";
    xml.push(
      `<row r="${i}"><c r="A${i}" t="s"><v>0</v></c><c r="B${i}"><v>${input}</v></c><c r="C${i}" t="b"><v>${i % 2}</v></c><c r="AZ${i}">${formula}${saved}</c></row>`,
    );
  }
  xml.push("</sheetData></worksheet>");
  return strToU8(xml.join(""));
}
function check(ok: unknown): asserts ok {
  if (!ok) throw Error("XLSX preservation benchmark mismatch");
}
function match(bytes: Uint8Array, expected: Uint8Array) {
  check(bytes?.length === expected.length);
  for (let n = 0; n < expected.length; n++)
    if (bytes[n] !== expected[n]) check(false);
}

/** Time cold worker jobs separately from preparing the fixture, importing
 * into an editor and independently checking every output part. Each edit
 * starts from the same original document. Retained bytes describe the two
 * host archive buffers only. No documents or file contents enter the report. */
export async function preservationWorkload(
  template: Uint8Array,
  rows: number,
  kind: CopyWorkload,
  codec: PreservationCodec,
  phase?: (step: CopyPhase) => void,
) {
  if (!Number.isSafeInteger(rows) || rows < 2 || rows > 100000)
    throw RangeError("Choose 2 to 100000 rows");
  const started = performance.now();
  const parts = unzipSync(template);
  parts[sheet] = worksheet(rows, kind);
  parts[strings] = strToU8(
    strFromU8(parts[strings]).replace('count="1"', 'count="' + rows + '"'),
  );
  const bytes = zipSync(parts, { mtime: epoch, level: 3 }).buffer;
  const initialBytes = bytes.byteLength;
  const formulaCells = kind === "formulas" ? rows : 0;
  if (formulaCells)
    parts[book] = strToU8(
      strFromU8(parts[book]).replace(
        "</sheets>",
        '</sheets><calcPr fullCalcOnLoad="1"/>',
      ),
    );
  phase?.("opening");
  const built = performance.now();
  const source = await codec.importXlsx(bytes);
  const opened = performance.now();
  const base = source.workbook.sheets[0];
  check(
    source.dialect === "transitional" &&
      !source.blocked.length &&
      base.rows === rows &&
      base.columns === 52 &&
      readStoredCell(base, { row: rows - 1, column: 1 }) === rows,
  );
  async function measure(row: number) {
    phase?.(row === 1 ? "first" : "last");
    const editor = createWorkbookEditor(source.workbook);
    const start = performance.now();
    editor.apply(editor.getChangeRevision(), [
      { sheetId: base.id, row: row - 1, column: 1, value: -7 },
    ]);
    const edited = performance.now();
    const result = await codec.preparePreservedXlsx(
      bytes,
      editor.getWorkbook(),
    );
    const prepared = performance.now();
    check(
      result.status === "ready" &&
        result.dialect === source.dialect &&
        result.changedCells === 1 &&
        result.editedSheets === 1 &&
        result.removedCaches === formulaCells &&
        result.recalculation === formulaCells > 0 &&
        result.changedParts === (formulaCells ? 2 : 1) &&
        result.retainedParts + result.changedParts === 7 &&
        bytes.byteLength === initialBytes,
    );
    const after = unzipSync(new Uint8Array(result.bytes));
    check(Object.keys(after).length === 7);
    for (const name of Object.keys(parts))
      match(
        after[name],
        name === sheet ? worksheet(rows, kind, row) : parts[name],
      );
    const checked = performance.now();
    return {
      cell: "B" + row,
      changedParts: result.changedParts,
      retainedParts: result.retainedParts,
      removedCaches: result.removedCaches,
      candidateBytes: result.bytes.byteLength,
      retainedArchiveBytes: initialBytes + result.bytes.byteLength,
      editMs: edited - start,
      prepareMs: prepared - edited,
      decodeMs: result.decodeMs,
      compareMs: result.compareMs,
      rewriteMs: result.rewriteMs,
      verifyMs: result.verifyMs,
      deliveryMs: result.deliveryMs,
      checkMs: checked - prepared,
    };
  }
  const runs = [await measure(1), await measure(rows)];
  return {
    scenario: "xlsx.preserve" as const,
    version: 1,
    dialect: source.dialect,
    rows,
    kind,
    columns: 52,
    populatedCells: rows * 4,
    formulaCells,
    inputBytes: initialBytes,
    peakMemoryBytes: null,
    setupMs: built - started,
    openMs: opened - built,
    importDecodeMs: source.decodeMs,
    importDeliveryMs: source.deliveryMs,
    runs,
  };
}
export type PreservationReport = Awaited<
  ReturnType<typeof preservationWorkload>
>;
