import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43137 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    p.setDefaultTimeout(2500);
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    const base = process.env.DATTAM_URL ?? server.resolvedUrls!.local[0];
    await p.goto(base);
    const links = p.locator("main a");
    await links.first().waitFor();
    const paths = await links.evaluateAll((a) =>
      a.map((el) => el.getAttribute("href")),
    );
    assert.equal(paths[0], "/spreadsheet/");
    assert.equal(new Set(paths).size, 12);
    await links.first().focus();
    await p.keyboard.press("Enter");
    const cell = p.locator("tbody td").first();
    await cell.waitFor();
    assert.equal(await cell.innerText(), "");
    assert.equal(await p.getByText("State inspector").count(), 0);
    await cell.click();
    await p.keyboard.press("Enter");
    await p.getByLabel("Cell value").fill("My sheet");
    await p.keyboard.press("Enter");
    await p.getByText("My sheet", { exact: true }).first().waitFor();
    const contents = () =>
      p.getByRole("link", { name: "All playgrounds" }).click();
    await p.context().setOffline(true);
    for (const name of [
      "Data grid",
      "Ranges",
      "Benchmarks",
      "Blank spreadsheet",
    ]) {
      await contents();
      await p.getByRole("link", { name, exact: true }).click();
      if (name === "Benchmarks")
        await p
          .getByRole("button", { name: "Run benchmark", exact: true })
          .waitFor();
    }
    await p.getByText("My sheet", { exact: true }).first().waitFor();
    await p.getByRole("button", { name: "Undo", exact: true }).click();
    assert.equal(await cell.innerText(), "");
    await p.goBack();
    await links.first().waitFor();
    await p.goForward();
    await cell.waitFor();
    await p.context().setOffline(false);
    await p.setViewportSize({ width: 375, height: 760 });
    for (const path of ["/", ...paths]) {
      await p.goto(new URL(path!, base).href);
      await p.locator("main").waitFor();
      if (path === "/" || path === "/spreadsheet/")
        assert(
          await p.evaluate(
            () => document.documentElement.scrollWidth <= innerWidth,
          ),
          path,
        );
      if (path !== "/")
        await p.getByRole("link", { name: "All playgrounds" }).waitFor();
      assert.match(await p.title(), /Dattam/);
    }
    assert.deepEqual(errors, []);
    console.log(
      "Index, blank sheet, undo, offline navigation and 12 direct routes passed",
    );
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
