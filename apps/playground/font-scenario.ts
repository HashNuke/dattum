import assert from "node:assert/strict";
import type { Locator, Page } from "playwright";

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

/** Dropdown arrows remain visible after changing choices and selection. */
export async function checkChevrons(p: Page) {
  const toggles = p.locator('.dattam-tools button[aria-haspopup="menu"]');
  await toggles.first().waitFor();
  const states = await toggles.evaluateAll((nodes) =>
    nodes.map((b) => {
      const style = getComputedStyle(b, "::after");
      return {
        id: b.getAttribute("data-command"),
        width: parseFloat(style.width),
        height: parseFloat(style.height),
        icon: style.backgroundImage + style.maskImage,
      };
    }),
  );
  assert(states.length >= 5);
  for (const colorScheme of ["dark", "light"] as const) {
    await p.emulateMedia({ forcedColors: "active", colorScheme });
    assert(
      await toggles
        .first()
        .evaluate(
          (b) =>
            getComputedStyle(b).color ===
            getComputedStyle(b, "::after").backgroundColor,
        ),
      "Keep the chevron legible in " + colorScheme + " forced colors",
    );
  }
  await p.emulateMedia({ forcedColors: "none", colorScheme: null });
  for (const arrow of states) {
    assert(arrow.width >= 20 && arrow.height >= 20, JSON.stringify(arrow));
    assert.match(arrow.icon, /svg/);
  }
  assert.equal(
    await p
      .locator('[data-command="bold"]')
      .evaluate((b) => getComputedStyle(b, "::after").content),
    "none",
  );
}
/** Change the sample in place and leave its chosen formats for the download check. */
export async function exerciseFonts(p: Page) {
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  const tool = (name: string) =>
    toolbar.getByRole("button", { name, exact: true });
  const option = (name: string) =>
    p.getByRole("menuitemradio", { name, exact: true });
  const pick = async (name: string, label: string) => {
    await tool(name).click();
    await option(label).click();
  };
  const cell = (row: number, col: number) =>
    p.locator('td[data-row="' + row + '"][data-column="' + col + '"]');
  const product = cell(1, 1);
  await product.click();
  await tool("Font").focus();
  await p.keyboard.press("ArrowDown");
  await option("Georgia").press("Enter");
  assert(
    await product.evaluate(
      (e) =>
        document.activeElement === e &&
        getComputedStyle(e).fontFamily.includes("Georgia"),
    ),
  );
  await pick("Size", "14");
  await tool("Text color").click();
  assert(
    await option("Blue").evaluate(
      (b) =>
        getComputedStyle(b, "::before").backgroundColor === "rgb(37, 84, 159)",
    ),
    "The popup should show named swatches",
  );
  await option("Blue").click();
  await pick("Fill color", "Mint");
  await checkChevrons(p);
  await checkFontEditor(product, false);
  await p.keyboard.press("Shift+ArrowDown");
  assert.equal(await tool("Font").getAttribute("aria-description"), "Mixed");
  await pick("Size", "16");
  await tool("Undo").click();
  assert.equal(
    await product.evaluate((td: HTMLElement) => td.style.fontSize),
    "14pt",
  );
  assert.equal(
    await cell(2, 1).evaluate((td: HTMLElement) => td.style.fontSize),
    "",
  );
  await product.click();
  await pick("Size", "Default size");
  assert.equal(
    await product.evaluate((td: HTMLElement) => td.style.fontSize),
    "",
  );
  await tool("Undo").click();
  await product.press("F2");
  assert.equal(await tool("Font").getAttribute("aria-disabled"), "true");
  await p.keyboard.press("Escape");
  assert.deepEqual(
    await product.evaluate((td: HTMLElement) => [
      td.style.fontSize,
      td.style.color,
      td.style.backgroundColor,
    ]),
    ["14pt", "rgb(37, 84, 159)", "rgb(216, 243, 222)"],
  );
  const blank = cell(1, 7);
  await blank.click();
  await pick("Size", "72");
  await checkFontEditor(blank, true);
  await checkFontEditor(cell(1, 2), false);
  await tool("Undo").click();
}
export async function phoneFonts(p: Page) {
  await checkChevrons(p);
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  await toolbar
    .getByRole("button", { name: "Fill color", exact: true })
    .click();
  const menu = p.getByRole("menu");
  assert(
    await menu.evaluate((e) => {
      const r = e.getBoundingClientRect();
      return (
        r.left >= 0 &&
        r.right <= innerWidth &&
        r.top >= 0 &&
        r.bottom <= innerHeight
      );
    }),
  );
  await p.getByRole("menuitemradio", { name: "Mint", exact: true }).click();
  assert.equal(
    await p
      .locator('td[tabindex="0"]')
      .evaluate((td) => (td as HTMLElement).style.backgroundColor),
    "rgb(216, 243, 222)",
  );
}
