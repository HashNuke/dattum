import { afterEach, expect, it, vi } from "vitest";
import { createSpreadsheet, createWorkbook } from "@dattum/core";
import { exportXlsx, pivotSourceCellLimit } from "./src/index.js";
import { encodeXlsx } from "./src/export.js";

afterEach(() => vi.unstubAllGlobals());

function oversized() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: ["Region", "Product", "Units", "Price", "Amount"].map(
          (value, column) => ({ row: 0, column, value }),
        ),
      },
      { id: "summary", name: "Summary" },
    ]),
  });
  editor.defineTable(0, {
    name: "Orders",
    sheetId: "sales",
    row: 0,
    column: 0,
    columns: 5,
    rows: 10002,
  });
  const book = editor.getWorkbook();
  const pivot = {
    source: "Orders",
    sheetId: "summary",
    revision: book.revision,
    definition: {
      row: "Region",
      column: "Product",
      value: "Amount",
      aggregate: "sum",
    },
  } as const;
  return { book, pivot };
}

for (const dialect of ["strict", "transitional"] as const) {
  it(`refuses an oversized ${dialect} pivot before cloning data`, async () => {
    const worker = vi.fn();
    vi.stubGlobal("Worker", worker);
    vi.stubGlobal("__DATTAM_WORKER__", "");
    const { book, pivot } = oversized();
    await expect(
      exportXlsx(book, {
        mode: "formatted",
        source: "new",
        blocked: [],
        dialect,
        pivot,
      }),
    ).rejects.toMatchObject({
      name: "XlsxError",
      code: "limit",
      message: expect.stringMatching(/50,000 source cells/),
    });
    expect(worker).not.toHaveBeenCalled();
    expect(pivotSourceCellLimit).toBe(50000);
  });
  it(`checks the same source-cell budget in the ${dialect} serializer`, () => {
    const { book, pivot } = oversized();
    expect(() => encodeXlsx(book, "formatted", pivot, dialect)).toThrow(
      expect.objectContaining({ code: "limit" }),
    );
  });
}
