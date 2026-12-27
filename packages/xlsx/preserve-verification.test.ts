import { readFileSync } from "node:fs";
import { strFromU8, strToU8 } from "fflate";
import { expect, it, vi } from "vitest";
import { createWorkbookEditor } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const fault = vi.hoisted<{ inject(parts: Record<string, Uint8Array>): void }>(
  () => ({ inject() {} }),
);
// Simulate a bad physical plan *before* compression. The mutation affects
// both the expected bytes and the zipped data. A byte comparison alone, or
// a second projection of just the displayed values, cannot catch these.
vi.mock("fflate", async (load) => {
  const lib = await load<typeof import("fflate")>();
  return {
    ...lib,
    zipSync(
      parts: Record<string, Uint8Array>,
      opts: import("fflate").ZipOptions,
    ) {
      fault.inject(parts);
      return lib.zipSync(parts, opts);
    },
  };
});
const table = "xl/sharedStrings.xml",
  sheet = "xl/worksheets/sheet1.xml",
  catalog = "xl/worksheets/sheet2.xml";
function replace(
  parts: Record<string, Uint8Array>,
  path: string,
  fn: (xml: string) => string,
) {
  const bytes = parts[path],
    value = strToU8(fn(strFromU8(bytes)));
  expect(value.length).toBe(bytes.length);
  expect(value).not.toEqual(bytes);
  bytes.set(value);
}
for (const dialect of ["strict", "transitional"])
  it.each(["opening sheet", "selection", "leftmost tab", "window"])(
    "catches an altered %s even with identical " + dialect + " cells",
    async (kind) => {
      const bytes = new Uint8Array(
        readFileSync(
          new URL("./fixtures/opening-" + dialect + ".xlsx", import.meta.url),
        ),
      );
      const { workbook } = await decodeXlsx(bytes);
      const editor = createWorkbookEditor(workbook);
      editor.apply(0, [
        { sheetId: workbook.sheets[0].id, row: 0, column: 1, value: 8 },
      ]);
      const inject = vi.fn((parts: Record<string, Uint8Array>) => {
        if (kind === "window") {
          replace(parts, catalog, (xml) =>
            xml.replace('workbookViewId="0"', 'workbookViewId="1"'),
          );
          return;
        }
        if (kind !== "leftmost tab")
          replace(parts, catalog, (xml) =>
            xml.replace('tabSelected="1"', 'tabSelected="0"'),
          );
        if (kind !== "selection")
          replace(parts, "xl/workbook.xml", (xml) =>
            kind === "opening sheet"
              ? xml.replace('activeTab="1"', 'activeTab="0"')
              : xml.replace('firstSheet="0"', 'firstSheet="1"'),
          );
      });
      fault.inject = inject;
      const result = await preservedXlsx(bytes, editor.getWorkbook());
      expect(inject).toHaveBeenCalledOnce();
      expect(result).toEqual({ status: "refused", reason: "verification" });
    },
  );

it.each(["count", "missing counters", "slots", "storage"] as const)(
  "checks %s even with identical logical values",
  async (problem) => {
    const storage = problem === "storage";
    const bytes = new Uint8Array(
      readFileSync(
        new URL(
          "./fixtures/" + (storage ? "dialect" : "labels") + "-strict.xlsx",
          import.meta.url,
        ),
      ),
    );
    const { workbook } = await decodeXlsx(bytes);
    const editor = createWorkbookEditor(workbook);
    const first = {
      sheetId: workbook.sheets[0].id,
      row: 0,
      column: 0,
      value: storage ? "Tea" : "Mocha",
    };
    editor.apply(0, storage ? [first, { ...first, row: 1 }] : [first]);
    const original = bytes.slice();
    const inject = vi.fn((parts: Record<string, Uint8Array>) => {
      switch (problem) {
        case "count":
          replace(parts, table, (x) => x.replace('count="6"', 'count="5"'));
          break;
        case "missing counters":
          replace(parts, table, (x) =>
            x.replace('count="6" uniqueCount="5"', (s) => " ".repeat(s.length)),
          );
          break;
        case "slots":
          replace(parts, table, (x) =>
            x.replace(/Coffee|Cocoa/g, (v) =>
              v === "Coffee" ? "Cocoa" : "Coffee",
            ),
          );
          for (const path of [sheet, catalog])
            replace(parts, path, (x) =>
              x.replace(/t="s"><v>([02])<\/v>/g, (raw, n) =>
                raw.replace(n, n === "2" ? "0" : "2"),
              ),
            );
          break;
        case "storage": {
          const a = 't="s"><v>0</v>',
            b = 't="inlineStr"><is><t>Tea</t></is>';
          replace(parts, sheet, (x) =>
            x.replace(a, "!HERE!").replace(b, a).replace("!HERE!", b),
          );
          break;
        }
      }
    });
    fault.inject = inject;
    const result = await preservedXlsx(bytes, editor.getWorkbook());
    expect(inject).toHaveBeenCalledOnce();
    expect(result).toEqual({ status: "refused", reason: "verification" });
    expect(bytes).toEqual(original);
  },
);
