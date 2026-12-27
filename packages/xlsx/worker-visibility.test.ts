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

it("rejects hidden worker replies outside the requested import policy", async () => {
  const { data, result } = await fixture();
  worker(result);
  for (const options of [{}, { includeHiddenSheets: false }])
    await expect(importXlsx(data.buffer, options)).rejects.toMatchObject({
      code: "unsupported",
    });
});

it("requires an ordinary option before requesting hidden content", async () => {
  const { data, result } = await fixture();
  worker(result);
  const get = vi.fn(() => true);
  for (const options of [
    Object.create(allow),
    Object.defineProperty({}, "includeHiddenSheets", { value: true }),
    Object.defineProperty({}, "includeHiddenSheets", { get, enumerable: true }),
  ])
    await expect(importXlsx(data.buffer, options)).rejects.toMatchObject({
      code: "unsupported",
    });
  expect(get).not.toHaveBeenCalled();
});

it.each(["hidden", "veryHidden", "unknown"])(
  "rejects a worker reply with opening tab set to %s",
  async (state) => {
    const { data, result } = await fixture();
    const activeSheetId =
      result.workbook.sheets.find((s) => s.visibility === state)?.id ??
      "absent";
    worker({ ...result, activeSheetId });
    await expect(importXlsx(data.buffer, allow)).rejects.toMatchObject({
      code: "invalid",
    });
  },
);

it("rejects missing or inconsistent source counts before returning any workbook", async () => {
  const { data, result } = await fixture();
  for (const sourceHiddenSheets of [
    undefined,
    { hidden: 2, veryHidden: 0 },
    { hidden: 1, veryHidden: 0 },
    { hidden: 0, veryHidden: 1 },
  ]) {
    worker({ ...result, workbook: { ...result.workbook, sourceHiddenSheets } });
    await expect(importXlsx(data.buffer, allow)).rejects.toMatchObject({
      code: "invalid",
    });
  }
  const { data: bytes, result: plain } = await fixture("dialect-strict");
  worker({
    ...plain,
    workbook: {
      ...plain.workbook,
      sourceHiddenSheets: result.workbook.sourceHiddenSheets,
    },
  });
  await expect(importXlsx(bytes.buffer, allow)).rejects.toMatchObject({
    code: "invalid",
  });
});

it("does not grant Show for a visible workbook opened with the opt-in", async () => {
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

it.each(["other", null, undefined])(
  "rejects an invalid dialect %s on a transferred workbook",
  async (dialect) => {
    const { data, result } = await fixture("dialect-strict");
    worker({ ...result, dialect });
    await expect(importXlsx(data.buffer)).rejects.toMatchObject({
      code: "invalid",
    });
  },
);

it("accepts only a supported pivot layout across the file boundary", async () => {
  const { data, result } = await fixture("pivot-strict");
  const { pivot } = result;
  expect(pivot).toBeDefined();
  worker(result);
  const loaded = await importXlsx(data.buffer);
  expect(loaded.pivot).toEqual(pivot);
  expect(Object.isFrozen(loaded.pivot?.definition)).toBe(true);
  for (const [change, code] of [
    [{ row: 1 }, "invalid"],
    [{ value: null }, "invalid"],
    [{ aggregate: "count" }, "unsupported"],
    [{ filter: { field: "Region", value: "East" } }, "unsupported"],
  ] as const) {
    worker({
      ...result,
      pivot: { ...pivot, definition: { ...pivot!.definition, ...change } },
    });
    await expect(importXlsx(data.buffer)).rejects.toMatchObject({ code });
  }
});

it("rejects a declaration that contradicts the workbook dialect", async () => {
  const { data, result } = await fixture("dialect-strict");
  expect(result.declaration).toBe("strict");
  worker({ ...result, dialect: "transitional" });
  await expect(importXlsx(data.buffer)).rejects.toMatchObject({
    code: "invalid",
  });
});

it("requires distinct visible pivot endpoints before handing out a report", async () => {
  const { data, result } = await fixture("pivot-strict");
  const { pivot } = result;
  expect(pivot).toBeDefined();
  for (const change of [
    { sheetId: pivot!.sourceSheetId },
    { sheetId: "absent" },
    { sourceSheetId: "absent" },
    { range: undefined },
  ]) {
    worker({ ...result, pivot: { ...pivot, ...change } });
    await expect(importXlsx(data.buffer)).rejects.toMatchObject({
      code: "invalid",
    });
  }
  const { data: bytes, result: hidden } = await fixture();
  for (const { id, visibility } of hidden.workbook.sheets) {
    if (!visibility || visibility === "visible") continue;
    const visible = visibleSheets(hidden.workbook)[0].id;
    for (const [sheetId, sourceSheetId] of [
      [id, visible],
      [visible, id],
    ]) {
      worker({ ...hidden, pivot: { ...pivot, sheetId, sourceSheetId } });
      await expect(importXlsx(bytes.buffer, allow)).rejects.toMatchObject({
        code: "invalid",
      });
    }
  }
});
