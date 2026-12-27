import { readFileSync } from "node:fs";
import { afterEach, expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbookPresenter,
  visibleSheets,
} from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import {
  createRestorableXlsx,
  importXlsx,
  exportXlsx,
  type XlsxImport,
} from "./src/index.js";

afterEach(() => vi.unstubAllGlobals());

async function fixture(name = "hidden-links-strict") {
  const data = new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
  const result = {
    ...(await decodeXlsx(data, true)),
    decodeMs: 1,
    deliveryMs: 1,
  };
  return { data, result };
}

// The worker and client never share an object. A real packed worker exercises
// the same handoff in Chromium.
function worker(reply: unknown, after?: () => void) {
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      onmessage!: (event: { data: unknown }) => void;
      terminate() {}
      postMessage() {
        this.onmessage({
          data: {
            sentAt: performance.timeOrigin + performance.now(),
            result: structuredClone(reply),
          },
        });
        after?.();
      }
    },
  );
}
const allow = { includeHiddenSheets: true };

it.each(["hidden-links-strict", "hidden-links-transitional", "hidden-calc"])(
  "restores only a verified normal sheet from %s once per actual import",
  async (name) => {
    const { data, result } = await fixture(name);
    worker(result);
    const input = await importXlsx(data.buffer, allow);
    const before = input.workbook;
    const ordinary = before.sheets.find((s) => s.visibility === "hidden")!;
    const id = ordinary.id;
    expect(Object.isFrozen(before.sheets)).toBe(true);
    for (const invalid of [
      { ...input },
      structuredClone(input),
      result,
      { ...input, blocked: [] },
      { ...input, workbook: structuredClone(before) },
      before,
    ]) {
      expect(() => createRestorableXlsx(invalid as XlsxImport)).toThrow(
        /original import/i,
      );
    }
    const { editor, visibility, ...other } = createRestorableXlsx(input);
    expect(other).toEqual({});
    expect(visibility).not.toHaveProperty("hide");
    expect(visibility.listHidden()).toEqual([{ id, label: ordinary.name }]);
    expect(() => createRestorableXlsx(input)).toThrow(/original import/i);
    const p = createWorkbookPresenter(editor);
    try {
      if (input.activeSheetId !== undefined) p.activate(input.activeSheetId);
      const initial = p.getSnapshot().sheetId;
      expect(visibility.show(0, id)).toEqual({ sheetId: id, revision: 1 });
      expect(p.getSnapshot()).toMatchObject({
        sheetId: initial,
        mode: "navigate",
      });
      p.activate(id);
      expect(p.getSnapshot().sheetId).toBe(id);
      const live = editor.getWorkbook();
      expect(live.sourceHiddenSheets).toEqual(before.sourceHiddenSheets);
      expect(visibleSheets(live)).toHaveLength(
        visibleSheets(before).length + 1,
      );
      expect(visibility.listHidden()).toEqual([]);
      expect(() => visibility.show(1, "99")).toThrow(
        expect.objectContaining({ code: "unavailable" }),
      );
      expect(() =>
        createAuthoredWorkbook({
          source: "new",
          visibility: true,
          workbook: structuredClone(live),
        }),
      ).toThrow(/imported/i);
      await expect(
        exportXlsx(live, { mode: "data-only", blocked: [] }),
      ).rejects.toMatchObject({ code: "unsupported" });
      expect(editor.undo()).toBe(true);
      expect(visibility.listHidden()).toHaveLength(1);
      expect(editor.redo()).toBe(true);
      expect(before.sheets.find((s) => s.id === id)?.visibility).toBe("hidden");
    } finally {
      p.dispose();
    }
    const next = await importXlsx(data.buffer, allow);
    expect(createRestorableXlsx(next).editor).not.toBe(editor);
  },
);

it("checks opt-in, physical hidden states and the owned source counts before granting Show", async () => {
  const { data, result } = await fixture();
  worker(result);
  const skipped = await importXlsx(data.buffer);
  expect(() => createRestorableXlsx(skipped)).toThrow(/original import/i);
  for (const sourceHiddenSheets of [
    undefined,
    { hidden: 2, veryHidden: 0 },
    { hidden: 1, veryHidden: 0 },
  ]) {
    worker({ ...result, workbook: { ...result.workbook, sourceHiddenSheets } });
    const input = await importXlsx(data.buffer, allow);
    expect(() => createRestorableXlsx(input)).toThrow(/original import/i);
  }
  const plain = await fixture("dialect-strict");
  worker(plain.result);
  expect(() => createRestorableXlsx(plain.result)).toThrow(/original import/i);
  const input = await importXlsx(plain.data.buffer, allow);
  expect(() => createRestorableXlsx(input)).toThrow(/original import/i);
});

it("does not grant a result when cancelled immediately after delivery", async () => {
  const { data, result } = await fixture();
  const controller = new AbortController();
  worker(result, () => controller.abort());
  await expect(
    importXlsx(data.buffer, { ...allow, signal: controller.signal }),
  ).rejects.toMatchObject({ code: "cancelled" });
});

it("keeps import evidence private to the receiving library instance", async () => {
  const { data, result } = await fixture();
  worker(result);
  const input = await importXlsx(data.buffer, allow);
  vi.resetModules();
  const second = await import("./src/index.js");
  expect(() => second.createRestorableXlsx(input)).toThrow(/original import/i);
  expect(createRestorableXlsx(input).visibility.getSnapshot().hidden).toBe(1);
});
