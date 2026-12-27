import { startExample } from "./example-mode.js";
import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const { measure } = startExample("agents");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43128 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    p.setDefaultTimeout(5000);
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    await p.goto(server.resolvedUrls!.local[0]);
    const b = (name: string) => p.getByRole("button", { name, exact: true });
    const see = (text: string) =>
      p.getByText(text, { exact: true }).first().waitFor();
    await p.getByRole("link", { name: "Agent tools", exact: true }).click();
    await b("Group sales").click();
    await see("West · 25.50");
    await see("East · 15.00");
    await b("Read rows").click();
    await see("Row 2 · East · Tea · 9");
    await b("Next page").click();
    await see("Row 5 · West · Coffee · 12");
    await b("Read rows").click();
    await p.getByLabel("Hide rows 4 and 5").check();
    await b("Next page").click();
    await see("stale_cursor");
    await b("West details").click();
    await see("No matching rows");
    await b("Read Price").click();
    await see("permission_denied");
    await p.locator("table.dattum td").nth(9).dblclick();
    const input = p.getByLabel("Cell value");
    await input.fill("18");
    await input.press("Enter");
    await b("Group sales").click();
    await see("East · 24.00");
    assert.equal(await p.getByText("West · 25.50", { exact: true }).count(), 0);
    if (measure) {
      await b("Run scans").click();
      await b("Cancel scans").click();
      await see("cancelled");
      for (const rows of ["50000", "100000"]) {
        await p.getByLabel("Scan rows").selectOption(rows);
        assert.equal(await p.locator("[data-report]").count(), 0);
        await b("Run scans").click();
        await p
          .locator('[data-report="' + rows + '"]')
          .waitFor({ timeout: 20000 });
        console.log(await p.locator("[data-report]").innerText());
      }
    } else {
      assert.equal(await p.locator("[data-report]").count(), 0);
    }
    await b("Reset Sales").click();
    await b("Propose correction").click();
    await see("C2 · 2 → 4");
    await see("E2 · 9 → 18");
    await b("Reject").click();
    await see("Rejected");
    await b("Propose correction").click();
    await b("Competing edit").click();
    await b("Approve").click();
    await see("conflict");
    await b("Propose correction").click();
    await p.getByLabel("Allow corrections").uncheck();
    await b("Approve").click();
    await see("permission_denied");
    await p.getByLabel("Allow corrections").check();
    await b("Propose correction").click();
    await b("Approve").click();
    await see("accepted");
    await b("Group sales").click();
    await see("East · 24.00");
    await b("Undo correction").click();
    await b("Group sales").click();
    await see("East · 16.00");
    await b("Propose text").click();
    await see("validation_failed");
    await b("Propose number").click();
    await see("p1 stock · 10 → 12");
    await b("Approve").click();
    await see("Strict stock · 12");
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
