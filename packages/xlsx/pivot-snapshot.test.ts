import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { afterAll, beforeAll, beforeEach, expect, it, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  readStoredCell,
  readTableSnapshot,
  withImportedTable,
} from "@dattum/core";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { unpack } from "./src/archive.js";
import { encodeXlsx } from "./src/export.js";
import { decodeParts, decodeXlsx } from "./src/import.js";
import { importXlsx } from "./src/index.js";
import { readPivot } from "./src/pivot-read.js";
import { installWriterWorker } from "./writer-harness.js";

vi.mock("@dattum/core", async (importOriginal) => {
  const core = await importOriginal<typeof import("@dattum/core")>();
  return {
    ...core,
    createWorkbookEditor: vi.fn(core.createWorkbookEditor),
    readTableSnapshot: vi.fn(core.readTableSnapshot),
  };
});
beforeAll(async () => {
  await installWriterWorker();
});
beforeEach(() => vi.clearAllMocks());
afterAll(() => vi.unstubAllGlobals());

const input = "xl/worksheets/sheet1.xml";
const fixture = (file: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + file + ".xlsx", import.meta.url)),
  );
const spec = {
  row: "Region",
  column: "Product",
  value: "Amount",
  aggregate: "sum",
} as const;
function replace(bytes: Uint8Array, file: string, from: string, to: string) {
  const files = unzipSync(bytes);
  const old = strFromU8(files[file]);
  expect(old).toContain(from);
  files[file] = strToU8(old.replace(from, to));
  return zipSync(files, { mtime: Date.now() });
}

function authored(dialect: "strict" | "transitional") {
  const model = salesTable();
  try {
    const sales = model.editor.getWorkbook();
    const [notes] = createWorkbook([{ id: "notes", name: "Notes" }]).sheets;
    const book = { ...sales, sheets: [...sales.sheets, notes] };
    const pivot = {
      source: "SalesData",
      sheetId: "summary",
      revision: book.revision,
      definition: spec,
    };
    return {
      book,
      pivot,
      bytes: encodeXlsx(book, "formatted", pivot, dialect),
    };
  } finally {
    model.dispose();
  }
}

for (const dialect of ["strict", "transitional"] as const) {
  const source = fixture(dialect === "strict" ? "pivot-strict" : "calc-pivot");
  const { book, pivot, bytes } = authored(dialect);
  for (const [type, original, stored] of [
    ["synthesized", source, "<v>9</v>"],
    ["named", bytes, "<f>C2*D2</f>"],
  ] as const) {
    it.each(["<v>9</v>", "<v>999</v>", ""])(
      "verifies a " +
        dialect +
        " " +
        type +
        " source at revision zero with cache %s",
      async (cached) => {
        const file = replace(original, input, stored, "<f>C2*D2</f>" + cached);
        const loaded = await decodeXlsx(file);
        expect(loaded.pivot?.definition).toEqual(spec);
        expect(
          readStoredCell(loaded.workbook.sheets[1], { row: 4, column: 3 }),
        ).toBe(40.5);
        expect(loaded.workbook.revision).toBe(0);
        expect(loaded.workbook.tables?.length ?? 0).toBe(
          type === "named" ? 1 : 0,
        );
        expect(createWorkbookEditor).not.toHaveBeenCalled();
        expect(readTableSnapshot).toHaveBeenCalledExactlyOnceWith(
          expect.objectContaining({ revision: 0 }),
          type === "named" ? "SalesData" : "PivotSource",
        );
      },
    );
  }
  it(
    "verifies the " +
      dialect +
      " report in the worker beside an unrelated hidden tab",
    async () => {
      const file = replace(
        bytes,
        "xl/workbook.xml",
        '<sheet name="Notes"',
        '<sheet state="veryHidden" name="Notes"',
      );
      const loaded = await importXlsx(new Uint8Array(file).buffer, {
        includeHiddenSheets: true,
      });
      expect(loaded.pivot?.definition).toEqual(spec);
      expect(loaded.workbook.sheets[2].visibility).toBe("veryHidden");
      expect(loaded.workbook.tables?.[0].ids[0]).toBe("SalesData:0:1");
      expect(loaded.blocked.join()).toContain("Pivot");
      expect(readTableSnapshot).toHaveBeenCalledOnce();
      expect(createWorkbookEditor).not.toHaveBeenCalled();
    },
  );
  it(
    "skips verification for an unsupported " + dialect + " source formula",
    async () => {
      const file = replace(
        source,
        input,
        "<v>9</v>",
        "<f>Summary!D5</f><v>9</v>",
      );
      const loaded = await decodeXlsx(file);
      expect(loaded.pivot).toBeUndefined();
      expect(loaded.warnings.join()).toContain("Pivot");
      expect(readTableSnapshot).not.toHaveBeenCalled();
    },
  );
  it("still requires an exact " + dialect + " export table name", () => {
    expect(() =>
      encodeXlsx(book, "formatted", { ...pivot, source: "salesdata" }, dialect),
    ).toThrow("Unsupported pivot source");
    expect(readTableSnapshot).not.toHaveBeenCalled();
  });
}

it.each(["collision", "overlap"])(
  "rejects a synthetic table %s before recalculation",
  async (kind) => {
    const parts = await unpack(fixture("pivot-strict"));
    const { document } = decodeParts(parts, (files, book, ...args) => {
      const [extra] = createWorkbook([
        {
          id: "notes",
          name: "Notes",
          cells: [{ row: 0, column: 0, value: "Comment" }],
        },
      ]).sheets;
      const checked = withImportedTable(
        { ...book, sheets: [...book.sheets, extra] },
        {
          name: kind === "collision" ? "pivotsource" : "RegionLabels",
          sheetId: kind === "collision" ? "notes" : book.sheets[0].id,
          row: 0,
          column: 0,
          rows: 2,
          columns: 1,
        },
      );
      return readPivot(files, checked, ...args);
    });
    expect(document.pivot).toBeUndefined();
    expect(document.warnings.join()).toContain("Pivot");
    expect(readTableSnapshot).not.toHaveBeenCalled();
  },
);
