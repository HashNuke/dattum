import { it, expect } from "vitest";
import { windowAt, jumpTo } from "./window";
it("keeps a bounded projection at both ends of a sparse sheet", () => {
  const size = { rows: 1048576, columns: 16384, width: 925, height: 530 };
  const top = windowAt(size, 0, 0);
  expect(top.window).toMatchObject({ row: 0, column: 0 });
  expect(top.height).toBeLessThan(16777216);
  const end = jumpTo(size, { row: 1048575, column: 16383 });
  const bottom = windowAt(size, end.left, end.top);
  expect(bottom.window.row + bottom.window.rows).toBe(1048576);
  expect(bottom.window.column + bottom.window.columns).toBe(16384);
  expect(bottom.window.rows * bottom.window.columns).toBeLessThan(1000);
  expect(bottom.top + 36 * (bottom.window.rows + 1)).toBeCloseTo(bottom.height);
});
it("can jump to representative and stress rows, preserving fractional scroll offsets", () => {
  for (const rows of [50000, 100000, 1048576]) {
    const size = { rows, columns: 100, width: 680, height: 400 };
    const target = { row: rows - 20, column: 45 };
    const pos = jumpTo(size, target);
    const { window, top, left } = windowAt(size, pos.left, pos.top);
    expect(window.row).toBeLessThanOrEqual(target.row);
    expect(window.row + window.rows).toBeGreaterThan(target.row);
    expect(top).toBeLessThanOrEqual(pos.top);
    expect(left).toBeLessThanOrEqual(pos.left);
  }
});
import { createAxis } from "@dattam/dom";
it("maps sparse pixel overrides in both directions without enumerating the sheet", () => {
  const axis = createAxis(36, 100000);
  expect(axis.offset(99999)).toBe(99999 * 36);
  axis.set(1, 72);
  axis.set(99998, 20);
  expect(axis.index(36)).toBe(1);
  expect(axis.index(107)).toBe(1);
  expect(axis.index(108)).toBe(2);
  expect(axis.offset(99999)).toBe(99999 * 36 + 20);
  expect(axis.index(axis.offset(99999))).toBe(99999);
  expect(axis.index(1e9)).toBe(99999);
  axis.set(1, 36);
  expect(axis.size(1)).toBe(36);
  expect(axis.overrides()).toEqual([[99998, 20]]);
  expect(axis.overrideCount).toBe(1);
  expect(() => axis.set(100000, 1)).toThrow();
  expect(() => axis.set(1, 0)).toThrow();
});
it("jumps and scrolls over variable row and column sizes", () => {
  const heights = createAxis(36, 100000),
    widths = createAxis(150, 100);
  heights.set(0, 100);
  widths.set(1, 500);
  const size = {
    rows: 100000,
    columns: 100,
    width: 680,
    height: 400,
    heights,
    widths,
  };
  const pos = jumpTo(size, { row: 400, column: 10 });
  expect(pos).toEqual({ top: 14464, left: 1850 });
  const slice = windowAt(size, pos.left, pos.top);
  expect(slice.window.row).toBe(397);
  expect(slice.left).toBe(widths.offset(8));
  expect(slice.top).toBe(heights.offset(397));
  expect(slice.width).toBe(84 + widths.offset(100));
});
it("keeps the existing node bound between cell boundaries", () => {
  const { window } = windowAt(
    { rows: 50000, columns: 52, width: 925, height: 530 },
    149,
    35,
  );
  expect(window.rows * window.columns).toBeLessThanOrEqual(264);
});

it.each([24, 28])(
  "uses the registered axes and header pixels in a dense %i px worksheet",
  (header) => {
    const size = {
      rows: 50000,
      columns: 16384,
      width: 1131,
      height: 681,
      header,
      gutter: 60,
      heights: createAxis(header, 1048576),
      widths: createAxis(108, 16384),
    };
    size.widths.set(5, 160);
    size.heights.set(45, 45);
    const home = windowAt(size, 0, 0);
    expect(home.width).toBe(60 + 16384 * 108 + 52);
    expect(home.height).toBe(header * 50000 + 45);
    const last = jumpTo(size, { row: 49999, column: 16383 });
    const view = windowAt(size, last.left, last.top);
    expect(last.left + size.width).toBe(home.width);
    expect(last.top + size.height).toBe(home.height);
    expect(view.left + view.tableWidth).toBe(home.width);
    expect(view.top + header * (view.window.rows + 1)).toBe(home.height);
    expect(view.window.row + view.window.rows).toBe(50000);
  },
);

it.each([
  [7000, 3800],
  [20000, 16000],
  [9600, 8000],
])(
  "bounds an unusually large %i × %i viewport at both sheet edges",
  (width, height) => {
    const size = {
      rows: 1048576,
      columns: 16384,
      width,
      height,
      header: 24,
      gutter: 76,
      heights: createAxis(24, 1048576),
      widths: createAxis(108, 16384),
    };
    for (const pos of [
      { row: 0, column: 0 },
      { row: 49121, column: 314 },
      { row: 1048575, column: 16383 },
    ]) {
      const jump = jumpTo(size, pos);
      const { window } = windowAt(size, jump.left, jump.top);
      expect(window.rows * window.columns).toBeLessThanOrEqual(10000);
      expect(window.row).toBeLessThanOrEqual(pos.row);
      expect(window.row + window.rows).toBeGreaterThan(pos.row);
      expect(window.column).toBeLessThanOrEqual(pos.column);
      expect(window.column + window.columns).toBeGreaterThan(pos.column);
    }
  },
);

it("preserves the bottom row when the browser clamps scroll before a width-dependent height limit takes effect", () => {
  const size = {
    rows: 1048576,
    columns: 16384,
    width: 7000,
    height: 3632,
    header: 24,
    gutter: 76,
    heights: createAxis(24, 1048576),
    widths: createAxis(108, 16384),
  };
  const clampedByBrowser = 16_000_000 - size.height;
  const edge = windowAt(size, 0, clampedByBrowser);
  expect(edge.window.row + edge.window.rows).toBe(1048576);
  expect(edge.restoreBottom).toBe(true);
  expect(windowAt(size, 0, clampedByBrowser - 10).restoreBottom).toBe(false);
});
