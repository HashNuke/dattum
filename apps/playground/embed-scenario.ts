import { type Page } from "playwright";
import assert from "node:assert/strict";
/** The same offline contract runs against installed artifacts and the live gallery. */
export async function exerciseHost(p: Page) {
  const sheet = p.locator("[data-embed]");
  const first = sheet.locator("td").first();
  await first.waitFor();
  const errors: string[] = [];
  const request = (r: { url(): string }) => {
    if (/^https?:/.test(r.url())) errors.push(r.url());
  };
  p.on("request", request);
  await p.context().setOffline(true);
  try {
    assert.equal(await first.innerText(), "Tea");
    assert.equal(
      await first.evaluate((e) => getComputedStyle(e).userSelect),
      "none",
    );
    await first.focus();
    await p.keyboard.press("F2");
    const edit = sheet.locator("td textarea");
    const firstEdit = await edit.evaluate(() => performance.now());
    await edit.fill("!");
    await p.keyboard.press("Enter");
    await sheet
      .getByText("Use a product name", { exact: false })
      .first()
      .waitFor();
    await edit.fill("Coffee");
    await p.keyboard.press("Enter");
    assert.equal(await first.innerText(), "Coffee");
    await first.click();
    const copied = await first.evaluate((cell) => {
      const data = new DataTransfer();
      cell.dispatchEvent(
        new ClipboardEvent("copy", {
          bubbles: true,
          cancelable: true,
          clipboardData: data,
        }),
      );
      return data.getData("text/plain");
    });
    assert.equal(copied, "Coffee");
    await p.keyboard.press("Control+b");
    assert.equal(
      await first.evaluate((e) => getComputedStyle(e).fontWeight),
      "700",
    );
    const toolbar = sheet.getByRole("toolbar");
    await toolbar.getByRole("button").first().focus();
    await p.keyboard.press("ArrowRight");
    await p.keyboard.press("Escape");
    assert(await first.evaluate((e) => document.activeElement === e));
    await first.evaluate((e) => {
      const data = new DataTransfer();
      data.setData("text/plain", "Pear\tApple");
      e.dispatchEvent(
        new ClipboardEvent("paste", {
          bubbles: true,
          cancelable: true,
          clipboardData: data,
        }),
      );
    });
    await sheet.getByRole("button", { name: "Confirm paste" }).click();
    assert.equal(await sheet.locator("td").nth(1).innerText(), "Apple");
    await p.getByRole("button", { name: "Remount", exact: true }).click();
    await sheet.getByText("Pear", { exact: true }).first().waitFor();
    await p.getByRole("button", { name: "Switch document" }).click();
    await sheet.getByText("Mint", { exact: true }).first().waitFor();
    assert.equal(await sheet.getByRole("grid").count(), 1);
    assert.deepEqual(errors, []);
    return firstEdit;
  } finally {
    p.off("request", request);
    await p.context().setOffline(false);
  }
}
