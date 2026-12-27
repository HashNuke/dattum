import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";
import { fileAction } from "./starter-scenario.js";
import { checkChevrons } from "./font-scenario.js";

/** Verify both layouts in one workspace, including real touch input on a narrow screen. */
export async function exerciseToolbar(browser: Browser, base: string) {
  for (const width of [1240, 375]) {
    const p = await browser.newPage({
      viewport: { width, height: 800 },
      hasTouch: width < 500,
    });
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    p.setDefaultTimeout(3000);
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      await p.locator("tbody td").first().waitFor();
      await toolbarActions(p, width < 500);
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

async function toolbarActions(p: Page, touch: boolean) {
  const tool = (id: string) =>
    p.locator('.dattum-tools [data-command="' + id + '"]');
  const cell = (x: number) =>
    p.locator('td[data-row="1"][data-column="' + x + '"]');
  const choose = (label: string) =>
    p.getByRole("menuitemradio", { name: label, exact: true });
  const container = p.locator(".dattum-toolbar");
  const bar = p.getByRole("toolbar");
  // The colored strip spans the command row and its pinned toggle. Inspect
  // both the scroll host and the shared background at desktop and touch widths.
  async function checkEdges() {
    assert.deepEqual(
      await container.evaluate((host) => {
        const ribbon = host.querySelector(".dattum-ribbon")!;
        const shelf = host.getBoundingClientRect();
        const bounds = host.parentElement!.getBoundingClientRect();
        const style = getComputedStyle(host);
        return {
          start: ribbon.getBoundingClientRect().left - bounds.left,
          end: bounds.right - shelf.right + parseFloat(style.paddingRight),
          background: getComputedStyle(host, "::before").borderRadius,
          ribbon: getComputedStyle(ribbon).borderRadius,
        };
      }),
      { start: 0, end: 0, background: "0px", ribbon: "0px" },
      "The toolbar should run squarely to both edges of the sheet",
    );
  }
  const menu = (name: string) => p.getByRole("menuitem", { name, exact: true });
  const view = (name: string) =>
    p.getByRole("menuitemcheckbox", { name, exact: true });
  const collapse = p.getByRole("button", { name: "Show or hide toolbar" });
  const press = async (target: ReturnType<typeof tool>) =>
    touch ? target.tap() : target.click();
  const color = async (x: number) =>
    cell(x).evaluate((e) => [
      (e as HTMLElement).style.color,
      (e as HTMLElement).style.backgroundColor,
    ]);
  const state = async () => container.getAttribute("data-layout");
  const ids = async () =>
    bar
      .locator("button")
      .evaluateAll((nodes) => nodes.map((e) => e.getAttribute("data-command")));
  assert.equal(
    await container.count(),
    1,
    "The starter uses the switchable toolbar",
  );
  assert.equal(await state(), "compact");
  await checkEdges();
  assert.equal(
    await p.getByRole("button", { name: "Home", exact: true }).count(),
    0,
  );
  async function visibleEnds(width: number) {
    const original = p.viewportSize()!;
    // Leave the last button partly visible. Native focus can otherwise
    // consider its visible sliver sufficient even with most of it clipped.
    if (!touch) await p.setViewportSize({ ...original, width });
    await bar.locator("button").first().focus();
    for (const key of ["Home", "End", "Home"] as const) {
      await p.keyboard.press(key);
      const buttons = bar.locator("button");
      const target = key === "End" ? buttons.last() : buttons.first();
      assert(
        await target.evaluate((e) => {
          const bounds = e.closest('[role="toolbar"]')!.getBoundingClientRect();
          const r = e.getBoundingClientRect();
          return (
            document.activeElement === e &&
            r.left >= bounds.left - 1 &&
            r.right <= bounds.right + 1
          );
        }),
        key + " must reveal the entire focused button inside the toolbar",
      );
    }
    await p.keyboard.press("Escape");
    if (!touch) await p.setViewportSize(original);
  }
  const commands = await ids();
  assert.deepEqual(commands.slice(0, 2), ["undo", "redo"]);
  assert.equal(commands.length, new Set(commands).size);
  assert((await bar.boundingBox())!.height <= (touch ? 56 : 46));
  assert(
    await bar.locator("button").evaluateAll((nodes) => {
      const centers = nodes.map((b) => {
        const r = b.getBoundingClientRect();
        return r.top + r.height / 2;
      });
      return Math.max(...centers) - Math.min(...centers) < 1;
    }),
    "Keep all button centers on a single row",
  );
  assert(
    await bar.evaluate((b) =>
      innerWidth < 500
        ? b.scrollWidth > b.clientWidth
        : b.scrollWidth <= b.clientWidth,
    ),
  );
  assert(
    await p.evaluate(() => document.documentElement.scrollWidth <= innerWidth),
  );
  await checkChevrons(p);
  for (const id of ["mergeCells", "unmergeCells", "clearContents"])
    assert.equal(await tool(id).locator("svg").count(), 1);
  await press(cell(1));
  await press(menu("Edit"));
  await press(menu("Clear contents"));
  assert.equal(await cell(1).innerText(), "");
  await press(tool("undo"));
  assert.equal(await cell(1).innerText(), "Tea");

  async function checkPaint(
    id: string,
    choice: string,
    code: string,
    label: string,
  ) {
    const paint = tool(id);
    const strip = await paint.evaluate((b) => {
      const style = getComputedStyle(b, "::after");
      return [
        style.backgroundColor,
        parseFloat(style.width),
        parseFloat(style.height),
      ];
    });
    assert.equal(strip[0], code);
    assert(Number(strip[1]) >= 18 && Number(strip[2]) >= 3);
    assert((await paint.getAttribute("aria-label"))!.includes(label));
    const arrow = (await tool(choice).boundingBox())!,
      primary = (await paint.boundingBox())!;
    assert(
      Math.abs(arrow.width - arrow.height) <= 2 &&
        Math.abs(arrow.height - primary.height) < 1,
    );
    assert(
      arrow.width >= (touch ? 36 : 28) &&
        Math.abs(primary.x + primary.width - arrow.x) < 2,
    );
  }
  await checkPaint("applyFill", "fillColor", "rgb(255, 242, 168)", "Yellow");
  await checkPaint("applyTextColor", "textColor", "rgb(187, 38, 51)", "Red");
  await press(cell(1));
  await press(tool("textColor"));
  await press(choose("Blue"));
  await press(tool("fillColor"));
  await press(choose("Mint"));
  const blue = "rgb(37, 84, 159)",
    mint = "rgb(216, 243, 222)";
  assert.deepEqual(await color(1), [blue, mint]);
  await checkPaint("applyFill", "fillColor", mint, "Mint");
  await checkPaint("applyTextColor", "textColor", blue, "Blue");
  await press(cell(2));
  await press(tool("applyTextColor"));
  await press(tool("applyFill"));
  assert.deepEqual(await color(2), [blue, mint]);
  await tool("applyFill").press("ArrowDown");
  assert.equal(await choose("Mint").getAttribute("aria-checked"), "true");
  await p.keyboard.press("Escape");
  assert(await tool("fillColor").evaluate((e) => e === document.activeElement));
  await press(tool("undo"));
  assert.deepEqual(await color(2), [blue, ""]);
  await checkPaint("applyFill", "fillColor", mint, "Mint");
  await p.keyboard.press("Shift+ArrowLeft");
  assert.equal(
    await tool("fillColor").getAttribute("aria-description"),
    "Mixed",
  );
  await press(tool("fillColor"));
  assert.equal(
    await p.getByRole("menuitemradio", { checked: true }).count(),
    0,
  );
  await press(choose("No fill"));
  assert.deepEqual(await color(1), [blue, ""]);
  await checkPaint("applyFill", "fillColor", mint, "Mint");
  await press(cell(1));
  await p.keyboard.press("F2");
  const editor = cell(1).locator("textarea");
  await editor.press("Home");
  await editor.press("ArrowRight");
  const draft = await editor.inputValue();
  await editor.press("F10");
  await p.keyboard.press("ArrowRight");
  await p.keyboard.press("ArrowRight");
  assert(await menu("View").evaluate((e) => e === document.activeElement));
  await p.keyboard.press("ArrowDown");
  assert.equal(
    await view("Compact toolbar").getAttribute("aria-checked"),
    "true",
  );
  await view("Grouped ribbon").press("Enter");
  assert.equal(await state(), "ribbon");
  await checkEdges();
  assert.deepEqual(await ids(), commands);
  const buttons = await tool("clearStyle").evaluate((button) =>
    Array.from(button.parentElement!.querySelectorAll("button"), (b) => ({
      top: b.getBoundingClientRect().top,
      height: b.getBoundingClientRect().height,
    })),
  );
  assert.equal(
    new Set(buttons.map((b) => b.top)).size,
    2,
    "Keep the four editing buttons in two rows",
  );
  assert(buttons.every((b) => b.height >= (touch ? 38 : 30)));
  assert(
    await editor.evaluate(
      (e: HTMLTextAreaElement) =>
        document.activeElement === e && e.selectionStart === 1,
    ),
  );
  assert.equal(await editor.inputValue(), draft);
  assert.equal(await tool("textColor").getAttribute("aria-disabled"), "true");
  const value = p.getByLabel("Cell value", { exact: true });
  await press(value);
  await value.press("Home");
  await p.keyboard.type("X");
  await press(menu("View"));
  await press(view("Compact toolbar"));
  await p.keyboard.type("Y");
  assert.equal(
    await value.inputValue(),
    "XY" + draft,
    "Preserve the value bar caret through pointer navigation",
  );
  await press(menu("View"));
  await press(view("Grouped ribbon"));
  await p.keyboard.press("Escape");
  await checkPaint("applyFill", "fillColor", mint, "Mint");
  await press(tool("undo"));
  assert.deepEqual(await color(1), [blue, mint]);
  await press(collapse);
  assert(!(await bar.isVisible()));
  await cell(1).press("Control+b");
  assert.equal(await tool("bold").getAttribute("aria-pressed"), "true");
  await press(collapse);
  assert.equal(await state(), "ribbon");
  await press(tool("undo"));
  await fileAction(p, "New blank workbook");
  assert.equal(await state(), "ribbon");
  await checkPaint("applyFill", "fillColor", "rgb(255, 242, 168)", "Yellow");
  await visibleEnds(1150);
  await press(menu("View"));
  await press(view("Compact toolbar"));
  assert.equal(await state(), "compact");
  await visibleEnds(1154);
  await fileAction(p, "Switch to Sales workbook");
  assert.equal(await state(), "compact");
  await checkPaint("applyTextColor", "textColor", blue, "Blue");
  assert.deepEqual(await color(1), [blue, mint]);
  // The expanded ribbon takes height away from the visible editing area.
  const row = await p.locator(".dattum-viewport").evaluate((el) => {
    const bottom = el.getBoundingClientRect().top + el.clientHeight;
    return (
      Array.from(el.querySelectorAll("tbody tr")).filter(
        (r) => r.getBoundingClientRect().bottom <= bottom,
      ).length - 1
    );
  });
  const last = p.locator('td[data-column="1"]').nth(row);
  await last.click();
  await p.keyboard.press("F2");
  const field = last.locator("textarea");
  await field.press("F10");
  await menu("View").press("ArrowDown");
  await view("Grouped ribbon").press("Enter");
  await p.evaluate(
    () =>
      new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      ),
  );
  assert(
    await field.evaluate((e) => {
      const viewport = e.closest(".dattum-viewport")!;
      return (
        document.activeElement === e &&
        e.getBoundingClientRect().bottom <=
          viewport.getBoundingClientRect().top + viewport.clientHeight + 1
      );
    }),
    "Changing layout must keep the active editor visible",
  );
}
