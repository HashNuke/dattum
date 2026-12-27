import { createWorkbookEditor, createCalculation } from "@dattam/core";
import type { XlsxImport, XlsxDialect, exportXlsx } from "@dattam/xlsx";
import type { XlsxInspection } from "@dattam/xlsx/inspect";
import { tableInput } from "./named-tables";

export type TableFileCodec = {
  exportXlsx: typeof exportXlsx;
  inspectXlsx(
    buffer: ArrayBuffer,
  ): Promise<Pick<XlsxInspection, "status" | "parts" | "dialect">>;
  importXlsx(
    buffer: ArrayBuffer,
  ): Promise<
    Pick<
      XlsxImport,
      "workbook" | "dialect" | "observedParts" | "blocked" | "pivot"
    >
  >;
};

/** Measure the public browser APIs separately. The same bytes must contain a
 * reachable table, reopen with the original binding and calculate every row.
 * Only this synthetic source is trusted for local formula evaluation. */
export async function tableFileWorkload(
  rows: 200 | 50000 | 100000,
  dialect: XlsxDialect,
  codec: TableFileCodec,
) {
  const start = performance.now();
  const editor = createWorkbookEditor(tableInput(rows));
  editor.defineTable(0, {
    sheetId: "s",
    name: "Orders",
    row: 0,
    column: 0,
    columns: 3,
    rows: rows + 1,
    product: { field: "Amount", left: "Units", right: "Price" },
  });
  editor.apply(editor.getChangeRevision(), [
    { sheetId: "s", row: rows, column: 0, value: 4 },
  ]);
  const ready = performance.now();
  const bytes = await codec.exportXlsx(editor.getWorkbook(), {
    source: "new",
    mode: "formatted",
    dialect,
    blocked: [],
  });
  const written = performance.now();
  const graph = await codec.inspectXlsx(bytes);
  const inspected = performance.now();
  const tables = graph.parts.filter((p) => p.role === "table");
  if (graph.status !== "indexed" || tables.length !== 1 || !tables[0].reachable)
    throw Error("Missing table in package graph");
  if (graph.dialect !== dialect) throw Error("Wrong package dialect");
  const result = await codec.importXlsx(bytes);
  const opened = performance.now();
  if (result.dialect !== dialect) throw Error("Wrong workbook dialect");
  const { workbook } = result;
  const table = workbook.tables?.[0];
  if (
    workbook.tables?.length !== 1 ||
    !table ||
    table.name !== "Orders" ||
    table.row !== 0 ||
    table.column !== 0 ||
    table.rows !== rows + 1 ||
    table.columns !== 3 ||
    table.product?.field !== "Amount" ||
    table.product.left !== "Units" ||
    table.product.right !== "Price" ||
    !result.blocked.length ||
    !result.observedParts.some((p) => p.path === tables[0].name)
  )
    throw Error("Missing table binding");
  const calc = createCalculation(createWorkbookEditor(workbook));
  let total = 0,
    lastAmount = 0;
  try {
    for (let row = 1; row <= rows; row++) {
      const actual = calc.read({ sheetId: table.sheetId, row, column: 2 });
      if (actual !== (row === rows ? 12 : 6))
        throw Error("Unexpected table result at row " + (row + 1));
      total += actual;
      lastAmount = actual;
    }
  } finally {
    calc.dispose();
  }
  return {
    scenario: "xlsx.table" as const,
    version: 1,
    dialect,
    rows,
    formulas: rows,
    total,
    lastAmount,
    parts: graph.parts.length,
    fileBytes: bytes.byteLength,
    setupMs: ready - start,
    writeMs: written - ready,
    inspectMs: inspected - written,
    openMs: opened - inspected,
    checkMs: performance.now() - opened,
  };
}
