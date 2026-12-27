import assert from "node:assert/strict";
import type { Page, Locator } from "playwright";

async function colors(layer: Locator, text: string) {
  assert.equal(await layer.count(), 1, "expected one syntax layer for " + text);
  assert.equal(await layer.getAttribute("aria-hidden"), "true");
  assert.equal(await layer.textContent(), text);
  return layer
    .locator('[data-kind="reference"]')
    .evaluateAll((parts) => parts.map((span) => getComputedStyle(span).color));
}

export async function alignment(layer: Locator) {
  const metrics = await layer.evaluate((el) => {
    const field = el.nextElementSibling as HTMLTextAreaElement;
    return [el, field].map((node) => {
      const s = getComputedStyle(node),
        r = node.getBoundingClientRect();
      return [
        r.x,
        r.y,
        r.width,
        r.height,
        s.font,
        s.lineHeight,
        s.letterSpacing,
        s.padding,
        s.textAlign,
        node.clientWidth,
        node.clientHeight,
        node.scrollLeft,
        node.scrollTop,
      ];
    });
  });
  assert.deepEqual(
    metrics[0],
    metrics[1],
    "the highlight layer must follow the actual input",
  );
}

/** Keep formula ink behind the native editors, with shared intent and caret placement. */
export async function exerciseHighlights(p: Page) {
  const cell = (at: string) =>
    p.locator(
      `td[data-column="${at.charCodeAt(0) - 65}"][data-row="${Number(at.slice(1)) - 1}"]`,
    );
  const bar = p.getByLabel("Cell value", { exact: true });
  const top = p.locator(".dattam-value-bar .dattam-syntax");
  const inside = p.locator("td .dattam-syntax");
  await cell("G2").click();
  const source = "=E2+E2*F2";
  const refs = await colors(top, source);
  assert.equal(refs.length, 3);
  assert.equal(refs[0], refs[1]);
  assert.notEqual(refs[0], refs[2]);
  await cell("G2").dblclick();
  const editor = cell("G2").locator("textarea");
  assert(await editor.evaluate((e) => document.activeElement === e));
  assert.deepEqual(await colors(inside, source), refs);
  await alignment(inside);
  await alignment(top);
  await editor.press("Home");
  await editor.press("ArrowRight");
  await p.keyboard.type("SUM(");
  assert.equal(await bar.inputValue(), "=SUM(E2+E2*F2");
  assert.deepEqual(await colors(inside, "=SUM(E2+E2*F2"), refs);
  await editor.press("Enter");
  assert(await editor.isVisible());
  assert.equal(
    await inside.locator('[data-kind="function"]').textContent(),
    "SUM",
  );
  await bar.click();
  await bar.press("Control+End");
  await p.keyboard.type(")");
  await colors(inside, "=SUM(E2+E2*F2)");
  assert(await bar.evaluate((e) => document.activeElement === e));
  await bar.press("Escape");
  await colors(top, source);
  assert.equal(await inside.count(), 0);
  await cell("H3").click();
  await p.keyboard.type('=IF(A1=1,"B2",A2)');
  const field = cell("H3").locator("textarea");
  assert.equal((await colors(inside, '=IF(A1=1,"B2",A2)')).length, 2);
  await field.evaluate((e) =>
    e.dispatchEvent(
      new CompositionEvent("compositionstart", { bubbles: true }),
    ),
  );
  assert.equal(await inside.isVisible(), false);
  await field.evaluate((e) =>
    e.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })),
  );
  await inside.waitFor();
  await p.emulateMedia({ forcedColors: "active" });
  assert.equal(await inside.isVisible(), false);
  await p.emulateMedia({ forcedColors: "none" });
  await inside.waitFor();
  await field.press("Control+a");
  await p.keyboard.type("=SUM(A1:A2)+");
  await p.keyboard.insertText("A1+".repeat(30) + "B3");
  await field.press("End");
  await p.waitForFunction(
    () => {
      const f = document.querySelector<HTMLTextAreaElement>("td textarea")!;
      return (
        f.scrollTop > 0 && f.previousElementSibling?.scrollTop === f.scrollTop
      );
    },
    {},
    { timeout: 2000 },
  );
  await alignment(inside);
  await field.press("Escape");
  await cell("H3").click();
  await cell("H3").press("F2");
  await p.keyboard.insertText("=1+2");
  assert.equal(
    await inside.count(),
    0,
    "inserting literal text must not grant formula intent",
  );
  assert.equal(await top.count(), 0);
  await field.press("Home");
  await field.press("Shift+ArrowRight");
  await p.keyboard.type("=");
  await colors(top, "=1+2");
  await colors(inside, "=1+2");
  await field.press("Control+z");
  assert.equal(await inside.count(), 0);
  await field.press("Escape");
  assert.equal(await cell("H3").innerText(), "");
}
