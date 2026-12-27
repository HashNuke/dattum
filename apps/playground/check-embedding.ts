import { chromium } from "playwright";
import { preview } from "vite";
import assert from "node:assert/strict";
import { exerciseHost } from "./embed-scenario.js";
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43144 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    p.setDefaultTimeout(3000);
    for (const name of [
      "Plain JavaScript",
      "Composed React",
      "Prebuilt React",
    ]) {
      await p.goto(server.resolvedUrls!.local[0] + "demos/embedding/");
      await p.getByLabel("Host type").selectOption(name);
      await exerciseHost(p);
      await p.getByLabel("Restock command").check();
      await p.getByRole("button", { name: "Restock", exact: true }).click();
      await p
        .locator("td")
        .getByText("In stock", { exact: true })
        .first()
        .waitFor();
      await p.getByRole("button", { name: "Copy example" }).click();
      assert(
        (await p.locator("textarea[readonly]").inputValue()).includes(
          "createWorkbookEditor",
        ),
      );
    }
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
