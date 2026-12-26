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
