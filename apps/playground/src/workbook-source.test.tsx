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

it("describes a native PivotTable and both links to its one cache", async () => {
  const { readFileSync } = await import("node:fs");
  const { decodeXlsx } = await import("../../../packages/xlsx/src/import");
  const data = new Uint8Array(
    readFileSync("packages/xlsx/fixtures/pivot-strict.xlsx"),
  );
  const file = {
    name: "pivot.xlsx",
    size: data.byteLength,
    arrayBuffer: async () => data.buffer,
  } as File;
  const session = await readLocalXlsx(
    file,
    {
      inputLimit: data.byteLength,
      exportXlsx: vi.fn(),
      importXlsx: async () => ({
        ...(await decodeXlsx(data)),
        decodeMs: 0,
        deliveryMs: 0,
      }),
    },
    new AbortController().signal,
    () => {},
  );
  try {
    const source = renderToStaticMarkup(<WorkbookSource session={session} />);
    expect(source).toContain("6 source parts");
    expect(source).toContain("1 PivotTable");
    expect(source).toContain("Sales!A1:E5");
    expect(source).toContain("Summary");
    expect(source).toContain("Sum of Amount");
    expect(source).toContain("Region");
    expect(source).toContain("Product");
    expect(source).toContain("original file");
    expect(source).toContain("rId1");
    expect(source).toContain(">source<");
    expect(source).toContain(">data<");
    expect(
      source.match(/<li[^>]*><bdi>xl\/pivotCache\/pivotCacheDefinition1.xml/g),
    ).toHaveLength(1);
    expect(
      renderToStaticMarkup(
        <WorkbookSource session={{ ...session, pivot: undefined }} />,
      ),
    ).not.toContain("1 PivotTable");
  } finally {
    session.presenter.dispose();
  }
});
