import assert from "node:assert/strict";
import type { Locator } from "playwright";

/** A formatted blank must reserve its line. Neighbors use the actual row height. */
export async function checkFontEditor(cell: Locator, replace: boolean) {
  await cell.click();
  await cell.press(replace ? "H" : "F2");
  const inline = cell.locator("textarea");
  const geometry = await inline.evaluate((e) => {
    const css = getComputedStyle(e);
    const line = parseFloat(css.lineHeight);
    const height = e.getBoundingClientRect().height;
    return {
      line,
      height,
      offset: parseFloat(css.paddingTop),
      center: (height - line) / 2,
      matches: css.fontSize === getComputedStyle(e.parentElement!).fontSize,
    };
  });
  assert(geometry.matches);
  assert(geometry.height >= geometry.line - 1, JSON.stringify(geometry));
  assert(
    Math.abs(geometry.center - geometry.offset) < 1,
    JSON.stringify(geometry),
  );
  await inline.press("Escape");
}
