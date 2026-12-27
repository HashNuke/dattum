import { afterAll, beforeAll, beforeEach, expect, it, vi } from "vitest";
import {
  createWorkbook,
  createAuthoredWorkbook,
  readStoredCell,
  type Workbook,
} from "@dattum/core";
import {
  importXlsx,
  createRestorableXlsx,
  exportXlsx,
  type ExportOptions,
} from "./src/index.js";
import type { WorkbookJob } from "./src/job.js";
import { hiddenOutputSample } from "./hidden-output-sample.js";
import { installWriterWorker } from "./writer-harness.js";
import { checkHiddenOutput } from "./hidden-output-contract.js";

const book = hiddenOutputSample();
const permission = {
  source: "new",
  includeHiddenSheets: true,
  blocked: [],
} as const;
type WriteJob = Extract<WorkbookJob, { workbook: Workbook }>;
const transfer = vi.fn((job: WriteJob): unknown => job);
beforeAll(async () => {
  await installWriterWorker((job) => ("workbook" in job ? transfer(job) : job));
});
beforeEach(() => {
  transfer.mockReset();
});
afterAll(() => vi.unstubAllGlobals());

for (const mode of ["data-only", "formatted"] as const) {
  for (const dialect of ["strict", "transitional"] as const) {
    it.each([
      [undefined, 1],
      ["13", 3],
    ] as const)(
      "transfers the " +
        dialect +
        " " +
        mode +
        " choice %s at physical index %i",
      async (activeSheetId, index) => {
        const out = await exportXlsx(book, {
          ...permission,
          mode,
          dialect,
          activeSheetId,
        });
        checkHiddenOutput(new Uint8Array(out), dialect, index, mode);
      },
    );
  }
  it.each([
    "source",
    "flag",
    "mode",
    "dialect",
    "manifest",
    "marker",
    "removed",
    "reordered",
    "renamed",
    "state",
    "original",
    "hidden choice",
    "different visible choice",
    "pivot",
  ])(
    "rejects a changed " + mode + " worker request with %s",
    async (change) => {
      transfer.mockClear();
      transfer.mockImplementationOnce((job) => {
        const { workbook } = job;
        const [a, b, c, d] = workbook.sheets;
        const withSheets = (...sheets: Workbook["sheets"]) => ({
          ...job,
          workbook: { ...workbook, sheets },
        });
        switch (change) {
          case "mode":
            return {
              ...job,
              mode: mode === "formatted" ? "data-only" : "formatted",
            };
          case "dialect":
            return { ...job, dialect: "strict" };
          case "source":
            return { ...job, source: undefined };
          case "flag":
            return { ...job, includeHiddenSheets: undefined };
          case "manifest":
            return { ...job, manifest: undefined };
          case "marker": {
            const original = JSON.parse(job.manifest);
            delete original.sourceHiddenSheets;
            return { ...job, manifest: JSON.stringify(original) };
          }
          case "removed":
            return withSheets(b, d);
          case "reordered":
            return withSheets(c, b, a, d);
          case "renamed":
            return withSheets(a, b, { ...c, name: "Updated" }, d);
          case "state":
            return withSheets(a, b, { ...c, visibility: "hidden" }, d);
          case "original":
            return {
              ...job,
              workbook: {
                ...workbook,
                sourceHiddenSheets: { hidden: 1, veryHidden: 1 },
              },
            };
          case "hidden choice":
            return { ...job, activeSheetId: a.id };
          case "different visible choice":
            return { ...job, activeSheetId: b.id };
          case "pivot":
            return {
              ...job,
              pivot: {
                source: "Orders",
                sheetId: b.id,
                revision: 0,
                definition: {
                  row: "Region",
                  column: "Product",
                  value: "Count",
                  aggregate: "sum",
                },
              },
            };
        }
      });
      await expect(
        exportXlsx(book, { ...permission, mode, activeSheetId: "13" }),
      ).rejects.toMatchObject({ name: "XlsxError" });
      expect(transfer).toHaveBeenCalledOnce();
    },
  );
  it(
    "requires a deliberate authored " +
      mode +
      " choice and empty blocked reasons",
    async () => {
      transfer.mockClear();
      const base = { ...permission, mode };
      const inherited = Object.assign(
        Object.create({ includeHiddenSheets: true }),
        { mode, source: "new", blocked: [] },
      );
      for (const invalid of [
        { ...base, source: undefined },
        { ...base, source: "import" },
        { ...base, blocked: ["protected"] },
        { ...base, blocked: undefined },
        { ...base, includeHiddenSheets: undefined },
        { ...base, includeHiddenSheets: 1 },
        { ...base, includeHiddenSheets: "true" },
        { ...base, includeHiddenSheets: false },
        { ...base, includeHiddenSheets: null },
        inherited,
      ]) {
        await expect(
          exportXlsx(book, invalid as ExportOptions),
        ).rejects.toMatchObject({ name: "XlsxError" });
      }
      expect(transfer).not.toHaveBeenCalled();
    },
  );
}

it("leaves all-visible archives unchanged with optional or affirmative permission", async () => {
  const plain = createWorkbook([{ id: "s", name: "Sales" }]);
  const clock = vi
    .spyOn(Date, "now")
    .mockReturnValue(new Date(2026, 0, 1, 1, 2, 4).getTime());
  try {
    for (const mode of ["formatted", "data-only"] as const) {
      const expected = await exportXlsx(plain, {
        mode,
        blocked: [],
        source: "new",
      });
      for (const flag of [undefined, false, true])
        expect(
          new Uint8Array(
            await exportXlsx(plain, {
              mode,
              ...permission,
              includeHiddenSheets: flag,
            }),
          ),
        ).toEqual(new Uint8Array(expected));
    }
  } finally {
    clock.mockRestore();
  }
});

it.each(["source", "includeHiddenSheets"] as const)(
  "rejects an inherited or computed %s without evaluating it",
  async (key) => {
    const options = { ...permission, mode: "formatted" } as const;
    const get = vi.fn(() => options[key]);
    const inherited = Object.create({ [key]: options[key] });
    for (const [k, v] of Object.entries(options))
      if (k !== key) inherited[k] = v;
    transfer.mockClear();
    for (const candidate of [
      inherited,
      Object.defineProperty({ ...options }, key, { get, enumerable: true }),
      Object.defineProperty({ ...options }, key, {
        value: options[key],
        enumerable: false,
      }),
    ]) {
      await expect(exportXlsx(book, candidate)).rejects.toMatchObject({
        name: "XlsxError",
      });
    }
    expect(transfer).not.toHaveBeenCalled();
    expect(get).not.toHaveBeenCalled();
  },
);

it("denies hidden report generation before worker startup", async () => {
  transfer.mockClear();
  const pivot = {
    source: "Orders",
    sheetId: "7",
    revision: 0,
    definition: {
      row: "Region",
      column: "Product",
      value: "Count",
      aggregate: "sum",
    },
  } as const;
  await expect(
    exportXlsx(book, { ...permission, mode: "formatted", pivot }),
  ).rejects.toMatchObject({
    code: "unsupported",
    message: expect.stringMatching(/pivot/i),
  });
  expect(transfer).not.toHaveBeenCalled();
});

it("does not copy hidden names or formulas into worker errors", async () => {
  const source = createWorkbook([
    { id: "a", name: "Main" },
    {
      id: "b",
      name: "NotesCanary",
      visibility: "veryHidden",
      cells: [{ row: 2, column: 1, value: { formula: "PrivateTag!A1+1" } }],
    },
  ]);
  for (const mode of ["data-only", "formatted"] as const) {
    const failed = exportXlsx(source, { ...permission, mode });
    await expect(failed).rejects.toMatchObject({
      code: "unsupported",
      message: expect.stringContaining("B3 on a hidden worksheet"),
    });
    await expect(failed).rejects.not.toThrow(/NotesCanary|PrivateTag/);
  }
});

const pair = () =>
  createWorkbook([
    { id: "a", name: "To hide", cells: [{ row: 0, column: 0, value: 17 }] },
    { id: "b", name: "Visible" },
  ]);
it("keeps the approved snapshot after Hide, Undo, Redo and Show", async () => {
  const { editor, visibility } = createAuthoredWorkbook({
    source: "new",
    visibility: true,
    workbook: pair(),
  });
  const options = { ...permission, mode: "formatted" } as const;
  async function check(hidden: boolean) {
    const output = await exportXlsx(editor.getWorkbook(), options);
    const reopened = await importXlsx(output, { includeHiddenSheets: true });
    expect(reopened.workbook.sheets.map((s) => s.visibility)).toEqual([
      hidden ? "hidden" : undefined,
      undefined,
    ]);
    expect(
      readStoredCell(reopened.workbook.sheets[0], { row: 0, column: 0 }),
    ).toBe(17);
  }
  visibility.hide(0, "a");
  await check(true);
  expect(editor.undo()).toBe(true);
  await check(false);
  expect(editor.redo()).toBe(true);
  await check(true);
  visibility.show(editor.getWorkbook().revision, "a");
  await check(false);
  visibility.hide(editor.getWorkbook().revision, "a");
  await check(true);
});

it.each(["data-only", "formatted"] as const)(
  "refuses %s copies after showing and editing the only hidden sheet of a new import",
  async (mode) => {
    const { editor: source, visibility: authored } = createAuthoredWorkbook({
      source: "new",
      visibility: true,
      workbook: pair(),
    });
    authored.hide(0, "a");
    const bytes = await exportXlsx(source.getWorkbook(), {
      ...permission,
      mode,
    });
    const original = await importXlsx(bytes, { includeHiddenSheets: true });
    const { editor, visibility } = createRestorableXlsx(original);
    const [{ id }] = visibility.listHidden();
    visibility.show(0, id);
    editor.apply(1, [{ sheetId: id, row: 0, column: 0, value: 19 }]);
    const snapshot = editor.getWorkbook();
    expect(snapshot.sourceHiddenSheets).toEqual({ hidden: 1, veryHidden: 0 });
    transfer.mockClear();
    for (const input of [snapshot, structuredClone(snapshot)]) {
      for (const flag of [undefined, false, true]) {
        const choice = flag === undefined ? {} : { includeHiddenSheets: flag };
        await expect(
          exportXlsx(input, { mode, blocked: [], source: "new", ...choice }),
        ).rejects.toMatchObject({ code: "unsupported" });
      }
    }
    expect(transfer).not.toHaveBeenCalled();
  },
);
