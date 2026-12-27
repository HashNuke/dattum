import { it, expect, vi } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { tableSample } from "../../../packages/xlsx/table-sample";
import { readLocalXlsx } from "./local-xlsx";
import { WorkbookSource } from "./WorkbookSource";

it("describes original table ranges and calculated fields across multiple sheets", async () => {
  const file = {
    name: "tables.xlsx",
    size: 1,
    arrayBuffer: async () => new ArrayBuffer(1),
  } as File;
  const book = tableSample();
  const session = await readLocalXlsx(
    file,
    {
      inputLimit: 4,
      exportXlsx: vi.fn(),
      importXlsx: async () => ({
        workbook: {
          ...book,
          sheets: book.sheets.map((sheet, i) =>
            i === 1 ? { ...sheet, name: "Tea's shelf" } : sheet,
          ),
        },
        dialect: "strict",
        declaration: "strict",
        edition: "unknown",
        warnings: [],
        blocked: ["tables"],
        observedParts: [],
        decodeMs: 0,
        deliveryMs: 0,
      }),
    },
    new AbortController().signal,
    () => {},
  );
  try {
    const result = renderToStaticMarkup(
      <WorkbookSource session={session} />,
    ).replaceAll("&#x27;", "'");
    expect(result).toContain("2 tables");
    expect(result).toContain("SalesData");
    expect(result).toContain("Sales!B4:D6");
    expect(result).toContain("Amount = Units × Unit price");
    expect(result).toContain("Inventory");
    expect(result).toContain("'Tea''s shelf'!A1:B3");
    expect(result).toContain("2 records");
  } finally {
    session.presenter.dispose();
  }
});
