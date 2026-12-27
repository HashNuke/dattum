import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it, vi } from "vitest";
import { importXlsx } from "./src/index.js";

const source = () =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
  );
function mutate(before: string, after: string, key = "xl/workbook.xml") {
  const files = unzipSync(source());
  files[key] = strToU8(strFromU8(files[key]).replace(before, after));
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
}

it("preserves observed package identity and stable import failures across structured clone", async () => {
  const stub = {
    postMessage: vi.fn(),
    onmessage: undefined as
      undefined | ((event: { data: unknown }) => Promise<void>),
  };
  vi.stubGlobal("self", stub);
  vi.stubGlobal("__DATTUM_WORKER__", "");
  const dispose = vi.fn();
  vi.stubGlobal(
    "Worker",
    class {
      terminate = dispose;
      onmessage!: (e: { data: unknown }) => void;
      postMessage(job: { bytes: ArrayBuffer }) {
        stub.postMessage.mockImplementationOnce((result: unknown) =>
          this.onmessage({ data: structuredClone(result) }),
        );
        void stub.onmessage!({
          data: structuredClone(job, { transfer: [job.bytes] }),
        });
      }
    },
  );
  try {
    await import("./src/worker.js");
    const bytes = source();
    const result = await importXlsx(bytes.buffer);
    expect(result).toMatchObject({
      dialect: "strict",
      edition: "unknown",
      declaration: "strict",
    });
    expect("compatibility" in result).toBe(false);
    expect(result.observedParts).toHaveLength(4);
    expect(Object.isFrozen(result.observedParts)).toBe(true);
    expect(result.observedParts.every(Object.isFrozen)).toBe(true);
    expect(bytes).toEqual(source());
    const savedView = await importXlsx(
      new Uint8Array(
        readFileSync(
          new URL("./fixtures/opening-strict.xlsx", import.meta.url),
        ),
      ).buffer,
    );
    expect(savedView.activeSheetId).toBe(savedView.workbook.sheets[1].id);
    expect(Object.isFrozen(savedView)).toBe(true);
    const recovered = await importXlsx(
      mutate(
        "<sheets>",
        '<bookViews><workbookView activeTab="9"/></bookViews><sheets>',
      ).buffer,
    );
    expect(recovered.openingIssue).toBe("invalid");
    expect(recovered.activeSheetId).toBeUndefined();
    await expect(
      importXlsx(
        mutate('conformance="strict"', 'conformance="transitional"').buffer,
      ),
    ).rejects.toMatchObject({ name: "XlsxError", code: "conflict" });
    await expect(
      importXlsx(
        mutate("<sheets>", '<workbookPr dateCompatibility="false"/><sheets>')
          .buffer,
      ),
    ).rejects.toMatchObject({ name: "XlsxError", code: "unsupported" });
    await expect(
      importXlsx(mutate("</workbook>", "").buffer),
    ).rejects.toMatchObject({ code: "corrupt" });
    for (const [from, to] of [
      ['<row r="2">', '<row hidden="1" r="2">'],
      [
        "<sheetData>",
        '<cols><col min="4" max="4" hidden="1"/></cols><sheetData>',
      ],
      ["<f>", '<f t="array">'],
    ]) {
      await expect(
        importXlsx(mutate(from, to, "xl/worksheets/sheet1.xml").buffer),
      ).rejects.toMatchObject({ code: "unsupported" });
    }
    await expect(
      importXlsx(mutate("Orders", "a".repeat(32768)).buffer),
    ).rejects.toMatchObject({ code: "limit" });
    await expect(
      importXlsx(
        mutate("Coffee", "a".repeat(32768), "xl/sharedStrings.xml").buffer,
      ),
    ).rejects.toMatchObject({ code: "limit" });
    await expect(
      importXlsx(mutate('sheetId="1"', 'state="hidden" sheetId="1"').buffer),
    ).rejects.toMatchObject({ code: "unsupported" });
    const projected = mutate("</workbook>", "<extLst/></workbook>");
    const before = projected.slice();
    const imported = await importXlsx(projected.buffer);
    expect(projected).toEqual(before);
    const report = imported.compatibility;
    expect(report?.partCount).toBe(1);
    expect(Object.isFrozen(report)).toBe(true);
    expect(Object.isFrozen(report!.parts)).toBe(true);
    expect(Object.isFrozen(report!.parts[0])).toBe(true);
    expect(report!.parts[0]).toMatchObject({ root: "workbook", extensions: 1 });
    expect(dispose).toHaveBeenCalledTimes(13);
    const hidden = new Uint8Array(
      readFileSync(
        new URL("./fixtures/hidden-links-strict.xlsx", import.meta.url),
      ),
    );
    const copy = hidden.slice();
    for (const options of [undefined, { includeHiddenSheets: false }]) {
      await expect(importXlsx(hidden.buffer, options)).rejects.toMatchObject({
        code: "unsupported",
      });
    }
    const opened = await importXlsx(hidden.buffer, {
      includeHiddenSheets: true,
    });
    expect(opened.activeSheetId).toBe("13");
    expect(opened.workbook.sourceHiddenSheets).toEqual({
      hidden: 1,
      veryHidden: 1,
    });
    expect(Object.isFrozen(opened.workbook.sourceHiddenSheets)).toBe(true);
    expect(opened.workbook.sheets.map((s) => s.visibility)).toEqual([
      "hidden",
      undefined,
      "veryHidden",
      undefined,
    ]);
    expect(opened.workbook.sheets.every(Object.isFrozen)).toBe(true);
    expect(opened.blocked.join()).toContain("2 hidden worksheets");
    expect(hidden).toEqual(copy);
    await expect(importXlsx(hidden.buffer)).rejects.toMatchObject({
      code: "unsupported",
    });
    expect(dispose).toHaveBeenCalledTimes(17);
  } finally {
    vi.unstubAllGlobals();
  }
});
