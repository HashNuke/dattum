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
