import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  formulaTools,
  projectWorksheetOrder,
  readStoredCell,
  copySelection,
  copyWorksheetText,
  createCalculation,
  type StoredValue,
  type WorkbookPresenter,
} from "./src/index.js";

const at = (row: number, column = 0) => ({ sheetId: "s", row, column });
function commands(p: WorkbookPresenter) {
  const { group, commands } = formulaTools();
  return createWorksheetMenus(
    p,
    {},
    { ribbon: [group], bar: [group], commands },
  );
}
function setup(rows: StoredValue[][]) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: rows.flatMap((values, row) =>
          values.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const menu = commands(p);
  const sum = () => menu.run("autoSum", "ribbon");
  const read = (row: number, column = 0) =>
    readStoredCell(editor.getWorkbook().sheets[0], at(row, column));
  return { editor, entry, p, menu, sum, read };
}
it("sums a contiguous run above a blank and keeps one reversible edit", async () => {
  const { p, sum, editor, read } = setup([
    ["Sales"],
    [2],
    [{ formula: "A2+1" }],
  ]);
  p.select(at(3));
  await sum();
  expect(read(3)).toEqual({ formula: "SUM(A2:A3)" });
  expect(p.getSnapshot().calculated!(at(3))).toBe(5);
  expect(editor.history()).toMatchObject({ undo: 1, redo: 0 });
  p.undo();
  expect(read(3)).toBeUndefined();
  p.redo();
  expect(read(3)).toEqual({ formula: "SUM(A2:A3)" });
  p.select(at(1));
  p.draft("4");
  p.commit();
  expect(p.getSnapshot().calculated!(at(3))).toBe(9);
  p.dispose();
});
it("sums to the left or just beyond a reversed selection, moving focus to its output", async () => {
  const { p, sum, read } = setup([
    [2, 3],
    [6, 7],
  ]);
  p.select(at(0, 2));
  await sum();
  expect(read(0, 2)).toEqual({ formula: "SUM(A1:B1)" });
  p.select(at(1, 1));
  p.extend(at(1, 0));
  await sum();
  expect(read(1, 2)).toEqual({ formula: "SUM(A2:B2)" });
  expect(p.getSnapshot().selection).toEqual({ row: 1, column: 2 });
  p.select(at(1, 2));
  p.extend(at(0, 2));
  await sum();
  expect(read(2, 2)).toEqual({ formula: "SUM(C1:C2)" });
  expect(p.getSnapshot().calculated!(at(2, 2))).toBe(18);
  p.dispose();
});
it("keeps source display local to a trusted presenter, with history, copy and number codes intact", async () => {
  const { p, entry, editor, menu } = setup([[0.125], [{ formula: "A1*2" }]]);
  const other = createWorkbookPresenter(editor, { entry });
  editor.applyFormats(0, [{ ...at(0), rows: 2, columns: 1, code: "0.0%" }]);
  p.select(at(1));
  const before = p.getSnapshot(),
    history = editor.history();
  const show = (v: WorkbookPresenter) =>
    v.project(2, 1).rows.map((r) => r.cells[0].text);
  await menu.run("showFormulas", "bar");
  expect(p.getSnapshot().showFormulas).toBe(true);
  expect(menu.items("ribbon")[1].pressed).toBe(true);
  expect(p.getSnapshot().selection).toEqual(before.selection);
  expect(show(p)).toEqual(["12.5%", "=A1*2"]);
  expect(show(other)).toEqual(["12.5%", "25.0%"]);
  expect(copyWorksheetText(p).text).toBe("25.0%");
  expect(copySelection(p, { representation: "raw" }).text).toBe("0.25");
  expect(() => copySelection(p, { formulas: true })).toThrow(/permitted/);
  expect(editor.history()).toEqual(history);
  expect(p.getSnapshot().book).toBe(before.book);
  await menu.run("showFormulas", "ribbon");
  expect(show(p)).toEqual(show(other));
  other.dispose();
  p.dispose();
});
it("rejects ambiguous runs, mixed lists, occupied targets, merges, and oversized areas without partial writes", async () => {
  const { p, sum, editor } = setup([[2, 7, "ABC"], [6], ["text"], [4]]);
  p.select(at(1, 1));
  await expect(sum()).rejects.toThrow(/both|direction|select/i);
  p.select(at(0));
  p.extend(at(1));
  await expect(sum()).rejects.toThrow(/occupied|empty/i);
  p.select(at(0));
  p.extend(at(0, 2));
  await expect(sum()).rejects.toThrow(/number|numeric/i);
  p.select(at(0));
  p.extend(at(1, 1));
  await expect(sum()).rejects.toThrow(/row or column/i);
  p.select(at(0));
  p.extend(at(10000));
  await expect(sum()).rejects.toThrow(/10,000/);
  p.selectColumn(1);
  await expect(sum()).rejects.toThrow();
  p.select(at(4));
  editor.applyLayout(0, [{ kind: "merge", ...at(4), rows: 1, columns: 2 }]);
  await expect(sum()).rejects.toThrow(/merge/i);
  expect(editor.getChangeRevision()).toBe(1);
  p.dispose();
});
it("refuses direct, indirect, range and observed circular targets", async () => {
  for (const source of ["A3+1", "B1+1", "SUM(A2:A3)", 'INDIRECT("A3")+1']) {
    const { editor, p, sum } = setup([
      [{ formula: source }, { formula: "A3+2" }],
      [3],
    ]);
    p.select(at(0));
    p.extend(at(1));
    await expect(sum(), source).rejects.toThrow(/circular/i);
    expect(editor.getChangeRevision()).toBe(0);
    p.dispose();
  }
});
it("requires a fresh permission, obeys validators and protects the active target on refusal", async () => {
  const { editor, p, sum, menu } = setup([[1], [2]]);
  const display = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  expect(
    commands(display)
      .items("ribbon")
      .every((c) => c.disabled),
  ).toBe(true);
  const snapshot = p.getSnapshot();
  p.extend(at(1));
  const { commands: list } = formulaTools();
  expect(() => list[0].run({ presenter: p, snapshot, origin: "bar" })).toThrow(
    /changed/i,
  );
  expect(() =>
    list[0].run({
      presenter: display,
      snapshot: p.getSnapshot(),
      origin: "bar",
    }),
  ).toThrow();
  const stop = editor.registerValidator(() => [
    {
      code: "blocked",
      message: "Ask the owner",
      field: "value",
      operationIndex: 0,
    },
  ]);
  await expect(sum()).rejects.toThrow("Ask the owner");
  expect(editor.getChangeRevision()).toBe(0);
  expect(p.getSnapshot().range).toEqual({
    row: 0,
    column: 0,
    rows: 2,
    columns: 1,
  });
  stop();
  p.dispose();
  await expect(menu.run("autoSum", "bar")).rejects.toThrow();
  expect(editor.getChangeRevision()).toBe(0);
  display.dispose();
});

it("protects the owner during validation and honors disposal or navigation during publication", async () => {
  for (const release of [true, false]) {
    const { p, sum, editor, read } = setup([[1], [2]]);
    p.extend(at(1));
    const other = setup([[3]]);
    const { commands: list } = formulaTools();
    for (const presenter of [{ ...p }, other.p])
      expect(() =>
        list[0].run({ presenter, snapshot: p.getSnapshot(), origin: "bar" }),
      ).toThrow();
    other.p.dispose();
    let attempts = 0;
    editor.registerValidator(() => {
      for (const action of list) {
        attempts++;
        expect(() =>
          action.run({
            presenter: p,
            snapshot: p.getSnapshot(),
            origin: "bar",
          }),
        ).toThrow();
      }
      expect(() => p.select(at(9))).toThrow();
      return [];
    });
    editor.subscribe(() => (release ? p.dispose() : p.select(at(6))));
    await sum();
    expect(attempts).toBe(2);
    expect(read(2)).toEqual({ formula: "SUM(A1:A2)" });
    if (!release)
      expect(p.getSnapshot().selection).toEqual({ row: 6, column: 0 });
    p.dispose();
  }
});

it("checks only contributing formulas and ignores unrelated conditional rules", async () => {
  const { p, editor, sum } = setup([
    [{ formula: "B1+1" }, 2, { formula: 'IF(FALSE,INDIRECT("C9"),0)' }],
    [4],
  ]);
  editor.setConditions(0, [
    {
      ...at(0, 1),
      rows: 1,
      columns: 1,
      expression: "B1>0",
      appearance: { bold: true },
    },
  ]);
  p.select(at(2));
  await sum();
  expect(p.getSnapshot().calculated!(at(2))).toBe(7);
  p.dispose();
});

it("reports the inspection limit without silently truncating ranges or inferring gaps", async () => {
  const { p, editor, sum } = setup([[{ formula: "SUM(B1:B10001)" }, 3], [4]]);
  p.select(at(2));
  await expect(sum()).rejects.toThrow(/verify/);
  p.select(at(1));
  p.extend(at(3));
  await expect(sum()).rejects.toThrow(/numbers/);
  p.select(at(1048574));
  p.extend(at(1048575));
  await expect(sum()).rejects.toThrow(/edge/);
  p.select(at(0, 16382));
  p.extend(at(0, 16383));
  await expect(sum()).rejects.toThrow(/edge/);
  expect(editor.getChangeRevision()).toBe(0);
  p.dispose();
});

it("keeps the ordered projection in sync and refuses an outdated view during commit", async () => {
  const { p, menu, editor } = setup([[{ formula: "B1+1" }, 2], [4]]);
  const list = formulaTools().commands;
  const snapshot = p.getSnapshot();
  let stale = false;
  editor.subscribeChanges(() => {
    try {
      list[1].run({ presenter: p, snapshot, origin: "bar" });
    } catch {
      stale = true;
    }
  });
  editor.apply(0, [{ ...at(0, 1), value: 3 }]);
  expect(stale).toBe(true);
  expect(p.getSnapshot().showFormulas).toBe(false);
  await menu.run("showFormulas", "bar");
  expect(
    projectWorksheetOrder(p.getSnapshot(), {
      row: 0,
      column: 0,
      rows: 2,
      columns: 1,
      header: false,
    }).rows[0].cells[0].text,
  ).toBe("=B1+1");
  p.dispose();
});

it("isolates observer failures after an accepted write and after a display toggle", async () => {
  const { p, menu, sum, read } = setup([[3], [5]]);
  p.extend(at(1));
  const notified = vi.fn();
  const caught = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    p.subscribe(() => {
      throw Error("Focus failed");
    });
    p.subscribe(notified);
    await sum();
    expect(read(2)).toEqual({ formula: "SUM(A1:A2)" });
    expect(p.getSnapshot().selection).toEqual({ row: 2, column: 0 });
    await menu.run("showFormulas", "bar");
    expect(p.getSnapshot().showFormulas).toBe(true);
    expect(notified).toHaveBeenCalledTimes(3);
    expect(caught).toHaveBeenCalledTimes(3);
  } finally {
    caught.mockRestore();
    p.dispose();
  }
});

it("skips listeners removed during an AutoSum notification", async () => {
  const { p, sum } = setup([[1], [2]]);
  p.extend(at(1));
  p.subscribe(() => p.dispose());
  const later = vi.fn();
  p.subscribe(later);
  await sum();
  expect(later).not.toHaveBeenCalled();
});

it("marks correctable AutoSum input with the actual occupied output and preserves the command rejection", async () => {
  const { p, sum, editor } = setup([[2], [3], [5]]);
  for (const [first, last] of [
    [2, 2],
    [0, 1],
    [1, 0],
  ]) {
    p.select(at(first));
    if (last !== first) p.extend(at(last));
    const before = p.getSnapshot();
    const failure = await sum().then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(failure).toBeInstanceOf(Error);
    expect(failure).toMatchObject({
      severity: "warning",
      message: expect.stringMatching(/A3.*empty/i),
    });
    expect(Object.getOwnPropertyDescriptor(failure, "severity")?.writable).toBe(
      false,
    );
    expect(p.getSnapshot()).toBe(before);
  }
  expect(editor.history()).toMatchObject({ undo: 0, redo: 0 });
  p.dispose();
});

it("keeps validator failures distinct even when they use the same text as selection guidance", async () => {
  const { p, sum, editor } = setup([[2], [3]]);
  const error = Error(
    "A3 already contains data. Choose an empty output cell for AutoSum.",
  );
  const stop = editor.registerValidator(() => {
    throw error;
  });
  p.select(at(2));
  await expect(sum()).rejects.toBe(error);
  expect(error).not.toHaveProperty("severity");
  stop();
  await sum();
  expect(editor.history().undo).toBe(1);
  p.dispose();
});
