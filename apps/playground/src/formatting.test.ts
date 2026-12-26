import { it, expect } from "vitest";
import { formatDemo, formatWorkload } from "./formatting";
it("rehearses a format, clear and unsupported code with both date systems", () => {
  for (const system of [1900, 1904] as const) {
    const m = formatDemo(system);
    expect(m.inspect()).toMatchObject({ raw: "0.125", display: "12.5%" });
    m.change("0.00");
    expect(m.inspect().display).toBe("0.13");
    m.change("General");
    expect(m.inspect().display).toBe("0.125");
    expect(() => m.change("[Blue]0")).toThrow();
    m.presenter.select({ row: 1, column: 2 });
    expect(m.inspect().display).toBe(
      system === 1900 ? "1900-02-29" : "1904-01-01",
    );
    m.dispose();
  }
});
it("checks formatting on the last row of a bounded window", () => {
  const m = formatWorkload(50);
  m.apply();
  m.jump(49);
  expect(m.presenter.project(10, 4).rows.at(-1)?.cells[0].text).toBe("12.5%");
  m.dispose();
});
it("compares raw and displayed data for the same anchor across a range", () => {
  const m = formatDemo(1900);
  m.presenter.extend({ row: 1, column: 1 });
  expect(m.inspect()).toMatchObject({ raw: "0.125", display: "12.5%" });
  m.change("0.0%");
  m.presenter.select({ row: 1, column: 1 });
  expect(m.inspect().display).toBe("123450.0%");
  m.dispose();
});
it("copies visual and numeric layers separately from values and compares shared styles", () => {
  const m = formatDemo(1900);
  m.style({ bold: true, fill: "#112233" });
  m.copyStyle();
  m.presenter.select({ row: 5, column: 1 });
  m.pasteStyle();
  expect(m.inspect()).toMatchObject({
    raw: "blank",
    code: "0.0%",
    appearance: { bold: true, fill: "#112233" },
  });
  m.style(null);
  expect(m.inspect().appearance).toBeUndefined();
  m.dispose();
  for (const total of [1, 32]) {
    const load = formatWorkload(100, total);
    load.apply();
    expect(load.stats().unique).toBe(total);
    expect(load.stats().bytes).toBeGreaterThan(1);
    load.dispose();
  }
});
it("preserves unrelated appearance attributes across a mixed selection", () => {
  const m = formatDemo(1900),
    a = { row: 1, column: 0 },
    b = { row: 1, column: 1 };
  m.presenter.select(b);
  m.style({ wrap: true, fill: "#FAFAFA" });
  m.presenter.select(a);
  m.presenter.extend(b);
  m.style({ bold: true });
  m.presenter.select(b);
  expect(m.inspect().appearance).toEqual({
    wrap: true,
    fill: "#FAFAFA",
    bold: true,
  });
  m.editor.undo();
  expect(m.inspect().appearance).toEqual({ wrap: true, fill: "#FAFAFA" });
  m.dispose();
});
it("merges blank cells, adjusts column width and unmerges without losing data", () => {
  const m = formatDemo(1900);
  m.presenter.extend({ row: 1, column: 1 });
  expect(() => m.layout("merge")).toThrow(/discard/);
  m.presenter.select({ row: 5, column: 0 });
  m.presenter.extend({ row: 6, column: 1 });
  m.layout("merge");
  expect(m.inspect().merged).toBe(true);
  m.layout(220);
  expect(m.inspect().width).toBe(220);
  m.layout("unmerge");
  expect(m.inspect().merged).toBe(false);
  m.dispose();
});
it("changes rule priority and threshold and clears conditional export blocks", () => {
  const m = formatDemo(1900);
  m.rules("enable");
  expect(m.inspect().condition.matches).toEqual([0, 1]);
  expect(m.inspect().condition.appearance?.fill).toBe("#C6F3E2");
  m.rules("reverse");
  expect(m.inspect().condition.appearance?.fill).toBe("#FFE1A8");
  m.rules("stop");
  expect(m.inspect().condition.matches).toEqual([0]);
  m.rules("threshold");
  expect(m.inspect().condition.matches).toEqual([1]);
  m.rules("clear");
  expect(m.inspect().condition.matches).toEqual([]);
  m.dispose();
});
