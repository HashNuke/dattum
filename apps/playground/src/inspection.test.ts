import { readFileSync } from "node:fs";
import { expect, vi, it } from "vitest";
import type { XlsxInspectionResult } from "@dattum/xlsx/inspect";
import { makeInventory } from "../../../packages/xlsx/src/inventory.js";
import { readReport } from "../../../packages/xlsx/src/report.js";
import { decodeXlsx } from "../../../packages/xlsx/src/import.js";
import { strToU8, unzipSync, zipSync, strFromU8 } from "fflate";
import { createInspector } from "./inspection.js";

const input = new Uint8Array(
  readFileSync(
    new URL(
      "../../../packages/xlsx/fixtures/calc-catalog.xlsx",
      import.meta.url,
    ),
  ),
);
async function setup(bytes = input) {
  const report = readReport(await makeInventory(bytes));
  const result = { ...report, reportBytes: 1200, deliveryMs: 1, inspectMs: 10 };
  const observedParts =
    report.status === "indexed" ? (await decodeXlsx(bytes)).observedParts : [];
  const inspect = vi.fn(async () => result);
  const presenter = createInspector({
    original: bytes.buffer,
    observedParts,
    inspect,
  });
  return { presenter, inspect, result, observedParts };
}
it("joins only this import's worksheet observations and distinguishes metadata and inert connections", async () => {
  const { presenter, inspect } = await setup();
  const update = vi.fn();
  const stop = presenter.subscribe(update);
  await presenter.start();
  expect(inspect).toHaveBeenCalledWith(
    input.buffer,
    expect.objectContaining({ signal: expect.any(AbortSignal) }),
  );
  expect(presenter.view().selected?.role).toBe("workbook");
  expect(presenter.view().report?.linkCount).toBe(8);
  presenter.filter("cells");
  expect(presenter.view().total).toBe(4);
  presenter.search("SHEET1");
  expect(presenter.view().total).toBe(1);
  const selected = presenter.view().selected!;
  expect(selected.name).toBe("xl/worksheets/sheet1.xml");
  expect(presenter.view().outgoing?.rows[0].target).toBe("external");
  const parent = presenter.view().incoming!.rows[0].owner;
  presenter.follow(parent);
  expect(presenter.view().selected?.name).toBe("xl/workbook.xml");
  expect(presenter.view().search).toBe("");
  expect(presenter.view().filter).toBe("all");
  presenter.follow("package");
  expect(presenter.view().selected?.name).toBe("_rels/.rels");
  expect(presenter.view().outgoing?.total).toBe(3);
  presenter.filter("structure");
  expect(presenter.view().total).toBe(4);
  presenter.filter("other");
  expect(presenter.view().total).toBe(3);
  presenter.search("missing");
  expect(presenter.view().items).toHaveLength(0);
  expect(presenter.view().selected).toBeUndefined();
  expect(presenter.view().incoming).toBeUndefined();
  expect(update).toHaveBeenCalled();
  stop();
});
it("bounds both lists and connections and follows a target outside the current page", async () => {
  const files = unzipSync(input);
  const root = "_rels/.rels";
  const links = [];
  for (let i = 0; i < 90; i++) {
    files["extra/item" + i + ".xml"] = strToU8("<item/>");
    links.push(
      '<Relationship Id="extra' +
        i +
        '" Type="urn:demo" Target="extra/item' +
        i +
        '.xml"/>',
    );
  }
  files[root] = strToU8(
    strFromU8(files[root]).replace(
      "</Relationships>",
      links.join("") + "</Relationships>",
    ),
  );
  const { presenter } = await setup(zipSync(files));
  await presenter.start();
  presenter.follow("package");
  const count = presenter.view().outgoing!.rows.length;
  expect(count).toBeLessThanOrEqual(10);
  presenter.connections("outgoing", 1);
  expect(presenter.view().outgoing!.offset).toBe(count);
  presenter.follow(presenter.view().report!.parts.at(-1)!.index);
  expect(presenter.view().items.length).toBeLessThanOrEqual(40);
  expect(presenter.view().items.at(-1)).toBe(presenter.view().selected);
  expect(presenter.view().outgoing!.offset).toBe(0);
  presenter.page(-1);
  expect(presenter.view().selected).toBe(presenter.view().items[0]);
  presenter.filter("other");
  expect(presenter.view().offset).toBe(0);
});
it("drops a late reply on cancellation, retries and clears stale failures", async () => {
  const { result, observedParts } = await setup();
  let reply!: (r: XlsxInspectionResult) => void;
  const waiting = new Promise<XlsxInspectionResult>((resolve) => {
    reply = resolve;
  });
  const inspect = vi.fn(
    async (buffer: ArrayBuffer, options?: { signal?: AbortSignal }) => {
      expect(buffer).toBe(input.buffer);
      expect(options?.signal).toBeDefined();
      return result;
    },
  );
  inspect
    .mockReturnValueOnce(waiting)
    .mockRejectedValueOnce(Error("private"))
    .mockResolvedValueOnce(result);
  const model = createInspector({
    original: input.buffer,
    observedParts,
    inspect,
  });
  const first = model.start();
  expect(model.view().status).toBe("loading");
  model.stop();
  expect(inspect.mock.calls[0][1]?.signal?.aborted).toBe(true);
  await model.start();
  expect(model.view().status).toBe("failed");
  reply(result);
  await first;
  expect(model.view().report).toBeUndefined();
  await model.start();
  expect(model.view().status).toBe("ready");
});
it("does not label a partial inventory as used for cells", async () => {
  const { presenter } = await setup(
    zipSync({ "[Content_Types].xml": strToU8("<x/>") }),
  );
  await presenter.start();
  expect(presenter.view().report?.status).toBe("partial");
  expect(presenter.view().selected?.disposition).toBe("unknown");
  expect(presenter.view().incoming).toBeUndefined();
});

it.each([
  [undefined, undefined],
  [{ directory: false, entries: 0 }, "ZIP32"],
  [{ directory: false, entries: 1 }, "ZIP64 (1 entry)"],
  [{ directory: false, entries: 3 }, "ZIP64 (3 entries)"],
  [{ directory: true, entries: 0 }, "ZIP64 (directory only)"],
  [{ directory: true, entries: 1 }, "ZIP64 (directory and 1 entry)"],
  [{ directory: true, entries: 7 }, "ZIP64 (directory and 7 entries)"],
] as const)(
  "describes the original storage %j without inferring an earlier report",
  async (zip64, label) => {
    const { result } = await setup();
    const presenter = createInspector({
      original: input.buffer,
      observedParts: [],
      inspect: async () => ({ ...result, zip64 }),
    });
    expect(presenter.view().storage).toBeUndefined();
    await presenter.start();
    expect(presenter.view().storage).toBe(label);
    presenter.search("foo");
    expect(presenter.view().storage).toBe(label);
    const retry = presenter.start();
    expect(presenter.view().storage).toBeUndefined();
    await retry;
  },
);
