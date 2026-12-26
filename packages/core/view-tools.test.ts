import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  viewTools,
} from "./src/index.js";

function fixture() {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { row: 0, column: 0, value: 1 },
          { row: 0, column: 1, value: { formula: "A1+1" } },
        ],
      },
      { id: "b", name: "Stock" },
    ]),
  });
  const first = createWorkbookPresenter(editor, { entry });
  const second = createWorkbookPresenter(editor, { entry });
  return { first, second };
}

it("keeps a frozen display per presenter, without touching shared data, selection, calculation or undo", () => {
  const { first, second } = fixture();
  first.draft("2");
  expect(first.commit()).toBe(true);
  first.undo();
  const before = first.getSnapshot();
  expect(before.canRedo).toBe(true);
  const model = viewTools(first);
  const original = model.getSnapshot();
  expect(original).toEqual({ zoom: 100, gridlines: true, formulaBar: true });
  expect(Object.isFrozen(original)).toBe(true);
  const observer = vi.fn();
  const stop = model.subscribe(observer);
  model.setZoom(150);
  model.setZoom(150);
  model.setGridlines(false);
  model.setFormulaBar(false);
  expect(viewTools(first)).toBe(model);
  expect(model.getSnapshot()).toEqual({
    zoom: 150,
    gridlines: false,
    formulaBar: false,
  });
  expect(Object.isFrozen(model.getSnapshot())).toBe(true);
  expect(viewTools(second).getSnapshot()).toEqual(original);
  expect(observer).toHaveBeenCalledTimes(3);
  expect(first.getSnapshot()).toBe(before);
  stop();
  model.setZoom(100);
  expect(observer).toHaveBeenCalledTimes(3);
  first.redo();
  expect(first.getSnapshot().revision).toBe(before.revision + 1);
  first.activate("b");
  expect(model.getSnapshot().formulaBar).toBe(false);
  first.dispose();
  second.dispose();
});

it("validates settings before changing or notifying and rejects use after disposal", () => {
  const { first } = fixture(),
    model = viewTools(first);
  const old = model.getSnapshot(),
    fn = vi.fn();
  const stop = model.subscribe(fn);
  for (const zoom of [25, 201, 101, NaN, "150", new Number(100)])
    expect(() => model.setZoom(zoom as 100)).toThrow(/zoom/i);
  expect(() => model.setFormulaBar(0 as never)).toThrow();
  expect(() => model.setGridlines(null as never)).toThrow();
  expect(model.getSnapshot()).toBe(old);
  first.dispose();
  expect(() => model.setZoom(200)).toThrow(/disposed/i);
  expect(() => model.subscribe(fn)).toThrow(/disposed/i);
  expect(() => viewTools(first)).toThrow(/disposed/i);
  expect(fn).not.toHaveBeenCalled();
  stop();
});

it("offers exact zoom levels and independent toggles in the View menu, with safe editing defaults", async () => {
  const { first, second } = fixture(),
    model = viewTools(first);
  const config = { bar: [model.group], commands: model.commands };
  const menu = createWorksheetMenus(first, {}, config);
  const checked = () =>
    menu
      .items("bar")
      .filter((item) => item.pressed)
      .map((item) => item.id);
  expect(checked()).toEqual([
    "view:gridlines",
    "view:formulaBar",
    "view:zoom100",
  ]);
  await menu.run("view:formulaBar", "bar");
  first.draft("=1", "formula");
  await expect(menu.run("view:formulaBar", "bar")).rejects.toThrow();
  const draft = first.getSnapshot();
  await menu.run("view:gridlines", "bar");
  for (const level of [50, 75, 100, 125, 150, 200]) {
    await menu.run("view:zoom" + level, "bar");
    expect(checked()).toEqual(["view:zoom" + level]);
  }
  expect(first.getSnapshot()).toBe(draft);
  first.cancel();
  const other = createWorksheetMenus(second, {}, config);
  await expect(other.run("view:gridlines", "bar")).rejects.toThrow();
  expect(model.getSnapshot().gridlines).toBe(false);
  expect(viewTools(second).getSnapshot().gridlines).toBe(true);
  first.dispose();
  await expect(menu.run("view:gridlines", "bar")).rejects.toThrow();
});

it("refuses direct stale commands and never applies an action to a different presenter", () => {
  const { first, second } = fixture(),
    view = viewTools(first);
  const cmd = view.commands[0];
  const snapshot = first.getSnapshot();
  const context = { presenter: first, snapshot, origin: "bar" as const };
  expect(() => cmd.run({ ...context, presenter: second })).toThrow();
  first.select({ row: 1, column: 0 });
  expect(() => cmd.run(context)).toThrow();
  expect(view.getSnapshot().gridlines).toBe(true);
});
it("rechecks the selection and display after a host callback before hiding a formula draft", () => {
  const { first } = fixture(),
    view = viewTools(first);
  const formulaBar = view.commands[1];
  function hide(closed: () => boolean) {
    return formulaBar.run({
      origin: "bar",
      presenter: first,
      snapshot: first.getSnapshot(),
      closed,
    });
  }
  expect(() =>
    hide(() => {
      first.draft("pending");
      return false;
    }),
  ).toThrow();
  expect(view.getSnapshot().formulaBar).toBe(true);
  first.cancel();
  expect(() =>
    hide(() => {
      view.setZoom(75);
      return false;
    }),
  ).toThrow();
  expect(view.getSnapshot()).toMatchObject({ formulaBar: true, zoom: 75 });
});
