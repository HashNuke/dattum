import {
  createWorkbookEditor,
  createWorkbook,
  readStoredCell,
  createCalculation,
} from "@dattam/core";
import type { XlsxInspection } from "@dattam/xlsx/inspect";
import type { XlsxDialect, XlsxObservedPart } from "@dattam/xlsx";
import type { TableFileCodec } from "./table-files";
import { pivotCells } from "./pivot-input";

export type PivotFileCodec = Omit<TableFileCodec, "inspectXlsx"> & {
  inspectXlsx(bytes: ArrayBuffer): Promise<XlsxInspection>;
} & Pick<typeof import("@dattam/xlsx"), "pivotSourceCellLimit" | "XlsxError">;

/** Export the same five-column source as the in-memory benchmark. A size
 * refusal measures admission only and never counts as a successful write. */
export async function pivotFileWorkload(
  rows: 200 | 10000 | 10001 | 50000 | 100000,
  dialect: XlsxDialect,
  codec: PivotFileCodec,
) {
  const { pivotSourceCellLimit, XlsxError } = codec;
  const start = performance.now();
  const editor = createWorkbookEditor(
    createWorkbook([
      { id: "s", name: "Sales", cells: pivotCells(rows) },
      { id: "summary", name: "Summary" },
    ]),
  );
  const columns = 5;
  editor.defineTable(0, {
    name: "Orders",
    sheetId: "s",
    row: 0,
    column: 0,
    columns,
    rows: rows + 1,
    product: { field: "Amount", left: "Units", right: "Price" },
  });
  editor.apply(editor.getChangeRevision(), [
    { sheetId: "s", row: rows, column: 2, value: 4 },
  ]);
  const book = editor.getWorkbook();
  const ready = performance.now();
  const cells = columns * rows;
  const run = { version: 1, dialect, rows, cells, setupMs: ready - start };
  let bytes: ArrayBuffer;
  try {
    bytes = await codec.exportXlsx(book, {
      source: "new",
      mode: "formatted",
      dialect,
      blocked: [],
      pivot: {
        source: "Orders",
        sheetId: "summary",
        revision: book.revision,
        definition: {
          row: "Region",
          column: "Product",
          value: "Amount",
          aggregate: "sum",
        },
      },
    });
  } catch (error) {
    if (
      cells > pivotSourceCellLimit &&
      error instanceof XlsxError &&
      error.code === "limit" &&
      error.message.includes("source cells")
    )
      return {
        ...run,
        scenario: "xlsx.pivot-limit" as const,
        limit: pivotSourceCellLimit,
        refusalMs: performance.now() - ready,
      };
    throw error;
  }
  if (cells > pivotSourceCellLimit) throw Error("Expected source cell limit");
  const written = performance.now();
  const graph = await codec.inspectXlsx(bytes);
  const inspected = performance.now();
  if (graph.status !== "indexed" || graph.dialect !== dialect)
    throw Error("Invalid pivot package");
  const {
    workbook,
    pivot,
    blocked,
    dialect: observed,
    observedParts,
  } = await codec.importXlsx(bytes);
  const opened = performance.now();
  verifyLinks(graph, observedParts);
  const [sales, summary] = workbook.sheets;
  const table = workbook.tables?.[0];
  const groups = 32;
  const total = readStoredCell(summary, { row: groups + 2, column: 3 });
  if (
    observed !== dialect ||
    !blocked.length ||
    table?.name !== "Orders" ||
    table.product?.field !== "Amount" ||
    table.rows !== rows + 1 ||
    pivot?.sourceSheetId !== sales.id ||
    pivot.sheetId !== summary.id ||
    pivot.range !== "A1:E" + (rows + 1) ||
    pivot.definition.row !== "Region" ||
    pivot.definition.column !== "Product" ||
    pivot.definition.value !== "Amount" ||
    pivot.definition.aggregate !== "sum" ||
    total !== rows * 6 + 6
  )
    throw Error("Invalid pivot report or source");
  const calc = createCalculation(createWorkbookEditor(workbook));
  try {
    const lastAmount = calc.read({ sheetId: sales.id, row: rows, column: 4 });
    if (lastAmount !== 12) throw Error("Last order was not recalculated");
    return {
      ...run,
      scenario: "xlsx.pivot" as const,
      total,
      groups,
      lastAmount,
      parts: graph.parts.length,
      fileBytes: bytes.byteLength,
      writeMs: written - ready,
      inspectMs: inspected - written,
      openMs: opened - inspected,
      checkMs: performance.now() - opened,
    };
  } finally {
    calc.dispose();
  }
}

// The report and workbook share one cache definition. Check the real
// owner/ID pairs and their targets against a separate package inspection.
function verifyLinks(
  graph: XlsxInspection,
  observed: readonly XlsxObservedPart[],
) {
  const expected = {
    table: ["worksheet"],
    pivotTable: ["worksheet"],
    pivotCacheDefinition: ["workbook", "pivotTable"],
    pivotCacheRecords: ["pivotCacheDefinition"],
  };
  for (const [role, owners] of Object.entries(expected)) {
    const parts = graph.parts.filter((p) => p.role === role);
    const target = parts[0];
    if (
      parts.length !== 1 ||
      !target.reachable ||
      graph.connectionCount(target.index, "incoming") !== owners.length
    )
      throw Error("Missing pivot package part");
    const links = observed.filter((link) => link.type.endsWith("/" + role));
    const incoming = graph.connections(target.index, "incoming");
    if (
      links.length !== owners.length ||
      !owners.every((owner) =>
        incoming.some((edge) => {
          if (
            edge.owner === "package" ||
            edge.kind !== role ||
            edge.target !== target.index
          )
            return false;
          const from = graph.parts[edge.owner];
          return (
            from?.role === owner &&
            links.some(
              (link) =>
                link.id === edge.id &&
                link.owner === from.name &&
                link.path === target.name,
            )
          );
        }),
      )
    )
      throw Error("Inconsistent pivot package links");
  }
}
