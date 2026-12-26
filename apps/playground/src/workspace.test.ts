import { it, expect, vi } from "vitest";
import { createWorkspace } from "./workspace";
import { copySelection } from "@dattam/core";

it("starts from real, undoable Sales calculations and a separately editable Inventory sheet", () => {
  const desk = createWorkspace();
  const { active } = desk.getSnapshot();
  const view = active.presenter;
  expect(view.getSnapshot()).toMatchObject({
    sheetId: "sales",
    revision: 0,
    canUndo: false,
  });
  expect(view.getSnapshot().book.sheets.map((s) => s.name)).toEqual([
    "Sales",
    "Inventory",
  ]);
  const amount = () => view.project(10, 5).rows[1].cells[4].text;
  const total = () => view.project(10, 5).rows[9].cells[4].text;
  expect(amount()).toBe("$9.00");
  expect(total()).toBe("$90.00");
  view.select({ row: 9, column: 4 });
  expect(view.getSnapshot().draft).toBe("=SUM(E2:E9)");
  view.select({ row: 9, column: 6 });
  expect(view.getSnapshot().draft).toBe("=SUM(G2:G9)");
  view.select({ row: 1, column: 2 });
  view.draft("4");
  expect(view.commit()).toBe(true);
  expect(amount()).toBe("$18.00");
  expect(total()).toBe("$99.00");
  view.activate("inventory");
  view.select({ row: 1, column: 0 });
  expect(copySelection(view).text).toBe("Tea");
  view.activate("sales");
  expect(view.getSnapshot().selection).toEqual({ row: 1, column: 2 });
  view.undo();
  expect(amount()).toBe("$9.00");
  expect(total()).toBe("$90.00");
  desk.dispose();
});

it("keeps sessions independent, including draft and paste review, and rejects closing the wrong revision", () => {
  const desk = createWorkspace();
  const starter = desk.getSnapshot().active;
  const notify = vi.fn();
  const stop = desk.subscribe(notify);
  desk.newBlank();
  const other = desk.getSnapshot().active;
  expect(other.id).not.toBe(starter.id);
  expect(copySelection(other.presenter).text).toBe("");
  expect(other.presenter.getSnapshot().canUndo).toBe(false);
  const before = other.presenter.getSnapshot();
  other.presenter.draft("unsaved");
  desk.switchTo(starter.id);
  expect(starter.presenter.getSnapshot().dirty).toBe(false);
  desk.switchTo(other.id);
  expect(other.presenter.getSnapshot().draft).toBe("unsaved");
  other.presenter.commit();
  expect(() => desk.close(other.id, before)).toThrow(/changed/);
  other.presenter.previewPaste("Review");
  desk.switchTo(starter.id);
  desk.switchTo(other.id);
  expect(other.presenter.getSnapshot().mode).toBe("review");
  other.presenter.cancel();
  expect(copySelection(other.presenter).text).toBe("unsaved");
  desk.close(other.id, other.presenter.getSnapshot());
  expect(desk.getSnapshot().active).toBe(starter);
  expect(() => desk.switchTo(other.id)).toThrow();
  expect(() => other.presenter.project(1, 1)).toThrow(/disposed/);
  expect(() =>
    desk.close(starter.id, starter.presenter.getSnapshot()),
  ).toThrow();
  expect(notify).toHaveBeenCalledTimes(6);
  stop();
  desk.dispose();
  expect(() => starter.presenter.project(1, 1)).toThrow(/disposed/);
  expect(() => desk.newBlank()).toThrow();
});
it("releases the closed view even if a subscriber throws", () => {
  const desk = createWorkspace();
  desk.newBlank();
  const doc = desk.getSnapshot().active;
  desk.subscribe(() => {
    throw Error("broken host");
  });
  expect(() => desk.close(doc.id, doc.presenter.getSnapshot())).toThrow(
    "broken host",
  );
  expect(() => doc.presenter.project(1, 1)).toThrow(/disposed/);
  desk.dispose();
});
it("opts both the starter and a blank workbook into safe scalar entry", () => {
  const desk = createWorkspace();
  for (const start of [true, false]) {
    if (!start) desk.newBlank();
    const p = desk.getSnapshot().active.presenter;
    p.select({ row: 0, column: 7 });
    p.draft("0.125");
    expect(p.commit()).toBe(true);
    expect(
      copySelection(p, { representation: "raw", format: "json" }).text,
    ).toContain('"type":"number"');
    expect(p.project(1, 8).rows[0].cells[7].text).toBe("0.125");
    p.draft("'0.125");
    expect(p.commit()).toBe(true);
    expect(p.getSnapshot().draft).toBe("'0.125");
    expect(p.previewPaste("007\tTRUE\t=2+2")).toBe(true);
    expect(p.getSnapshot().paste?.map((c) => c.value)).toEqual([
      "007",
      true,
      "=2+2",
    ]);
    p.cancel();
  }
  desk.dispose();
});
it("shows the rate as a percentage while after-tax totals use the underlying fraction", () => {
  const desk = createWorkspace(),
    p = desk.getSnapshot().active.presenter;
  const row = () =>
    p
      .project(10, 8)
      .rows[1].cells.slice(4, 7)
      .map((c) => c.text);
  expect(row()).toEqual(["$9.00", "12.5%", "$10.13"]);
  p.select({ row: 1, column: 5 });
  expect(p.getSnapshot().draft).toBe("0.125");
  p.draft("10%");
  expect(p.commit()).toBe(true);
  expect(row()).toEqual(["$9.00", "10.0%", "$9.90"]);
  p.undo();
  expect(row()[1]).toBe("12.5%");
  desk.dispose();
});
it("continues the Sales tax column for new entries while preserving labels and identifiers", () => {
  const desk = createWorkspace(),
    p = desk.getSnapshot().active.presenter;
  const shown = (row: number) => p.project(15, 7).rows[row].cells[5].text;
  p.select({ row: 10, column: 5 });
  p.draft("10");
  expect(p.commit()).toBe(true);
  expect(shown(10)).toBe("10.0%");
  expect(p.getSnapshot().draft).toBe("0.1");
  p.select({ row: 11, column: 5 });
  p.draft("007");
  expect(p.commit()).toBe(true);
  expect(shown(11)).toBe("007");
  expect(shown(0)).toBe("Tax rate");
  desk.dispose();
});
it("opts both authored sheets and blank documents into direct formula editing", () => {
  const desk = createWorkspace();
  const starter = desk.getSnapshot().active.presenter;
  starter.select({ row: 1, column: 4 });
  expect(starter.getSnapshot()).toMatchObject({
    formulaDraft: true,
    readOnly: false,
    draft: "=C2*D2",
  });
  starter.draft("=C2*D2*2", "formula");
  desk.newBlank();
  const blank = desk.getSnapshot().active.presenter;
  blank.draft("=2+2", "formula");
  expect(blank.commit()).toBe(true);
  expect(blank.project(1, 1).rows[0].cells[0].text).toBe("4");
  desk.switchTo(0);
  expect(starter.getSnapshot()).toMatchObject({
    mode: "edit",
    formulaDraft: true,
    draft: "=C2*D2*2",
  });
  expect(starter.commit()).toBe(true);
  expect(starter.project(10, 6).rows[9].cells[4].text).toBe("$99.00");
  desk.dispose();
});
