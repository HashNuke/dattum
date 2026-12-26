import { it, expect } from "vitest";
import {
  createDataGrid,
  createRecordPresenter,
  copySelection,
  validateRecords,
} from "@dattam/core";
import { rateColumn, showRates } from "./rate";

function setup() {
  const grid = createDataGrid({
    strict: true,
    columns: [{ field: "stock", title: "Stock", type: "number" }, rateColumn],
    rows: [0.125, 0.05, 1, null].map((rate, i) => ({
      id: "r" + i,
      stock: 10,
      rate,
    })),
  });
  const p = createRecordPresenter(grid);
  p.select({ id: "r0", field: "rate" });
  const off = showRates(p);
  return { p, grid, off };
}
it("formats only a nullable rate and leaves the field, sort, draft and history independent", () => {
  const { p, grid, off } = setup();
  const values = () => p.getSnapshot().state.rows.map((r) => r.rate);
  expect(p.getSnapshot()).toMatchObject({
    display: "12.5%",
    value: 0.125,
    canUndo: false,
  });
  p.sort("rate");
  expect(values()).toEqual([0.05, 0.125, 1, null]);
  expect(p.getSnapshot()).toMatchObject({
    target: { id: "r0", field: "rate" },
    index: 1,
  });
  p.sort("rate");
  expect(values()).toEqual([1, 0.125, 0.05, null]);
  p.sort("rate");
  expect(values()).toEqual([0.125, 0.05, 1, null]);
  p.select({ id: "r0", field: "stock" });
  expect(p.getSnapshot().display).toBe("10");
  p.select({ id: "r3", field: "rate" });
  expect(p.getSnapshot().display).toBe("");
  p.select({ id: "r0", field: "rate" });
  p.formatters.configure("de-DE");
  expect(p.getSnapshot().display).toMatch(/^12,5\s%$/);
  p.input("12.5");
  expect(p.commit()).toBe(false);
  off();
  expect(p.getSnapshot()).toMatchObject({
    value: 0.125,
    display: "0.125",
    draft: "12.5",
    error: { code: "invalidText" },
  });
  p.cancel();
  expect(grid.getState()).toMatchObject({ revision: 0, canUndo: false });
  p.dispose();
  off();
  expect(() => showRates(p)).toThrow(/disposed/);
});
it("distinguishes displayed clipboard text from raw numeric input and rejects percent text on paste", () => {
  const { p } = setup();
  const display = copySelection(p).text;
  const raw = copySelection(p, { representation: "raw" }).text;
  expect(display).toBe("12.5%");
  expect(raw).toBe("0.125");
  p.select({ id: "r1", field: "rate" });
  expect(p.paste(display)).toBe(false);
  expect(p.getSnapshot()).toMatchObject({
    value: 0.05,
    error: { field: "rate", code: "invalidText" },
  });
  expect(p.paste(raw)).toBe(true);
  expect(p.getSnapshot()).toMatchObject({ value: 0.125, display: "12.5%" });
  p.undo();
  expect(p.getSnapshot().value).toBe(0.05);
  expect(
    validateRecords([rateColumn], [{ id: "invalid", rate: 1.25 }]).ok,
  ).toBe(false);
  for (const [text, display] of [
    ["0", "0.0%"],
    ["1", "100.0%"],
    ["0.1255", "12.6%"],
  ]) {
    p.input(text);
    expect(p.commit()).toBe(true);
    expect(p.getSnapshot().display).toBe(display);
  }
  p.dispose();
});
