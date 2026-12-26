import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43132 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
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
    await b("Pivots").click();
    await see("SalesData · A1:E5");
    await see("Table $40.50");
    await b("Try duplicate headers").click();
    await see("Duplicate table header");
    await b("Sort units").click();
    await p.getByLabel("Source filter").selectOption("Tea");
    await p.getByLabel("Units in C2").fill("4");
    await b("Save C2").click();
    await see("Table $49.50");
    await b("Append West Tea").click();
    await see("Fixed $49.50");
    await see("Table $54.00");
    await see("C6*D6");
    await b("Undo source").click();
    await see("Table $49.50");
    await b("Redo source").click();
    await see("Table $54.00");
    await b("Reset Sales").click();
    await see("Table $40.50");
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
