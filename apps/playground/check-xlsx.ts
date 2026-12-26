import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { chromium } from "playwright";
import { preview } from "vite";

const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43127 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
  });
  try {
    const page = await browser.newPage();
    page.setDefaultTimeout(5000);
    const requests: string[] = [];
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const open = (file: string) =>
      page.locator("input[type=file]").setInputFiles(file);
    const fixture = "packages/xlsx/fixtures/stock.xlsx";
    await page.goto(server.resolvedUrls!.local[0]);
    await page.getByText("Ready for offline use").waitFor();
    page.on("request", (r) => {
      if (/^https?:/.test(r.url())) requests.push(r.url());
    });
    await page.context().setOffline(true);
    await open(fixture);
    await button("Orders").waitFor();
    const edit = async (text: string) => {
      const field = page.getByLabel("Cell value");
      await field.fill(text);
      await field.press("Enter");
    };
    await edit("Coffee");
    await button("Orders").click();
    const b2 = page.getByRole("gridcell", { name: "5", exact: true });
    await b2.click();
    await edit("bad");
    await page.getByRole("alert").waitFor();
    await edit("9");
    await button("Undo").click();
    await b2.waitFor();
    await edit("17");
    const download = async (label: string) => {
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        button(label).click(),
      ]);
      return download.path();
    };
    assert.deepEqual(
      await readFile(await download("Download original")),
      await readFile(fixture),
    );
    await button("Download data-only copy").click();
    await page.getByText(/Styles, drawings/).waitFor();
    const file = await download("Confirm download");
    if (process.env.DATTAM_COPY)
      await import("node:fs/promises").then((fs) =>
        fs.copyFile(file, process.env.DATTAM_COPY!),
      );
    await open(file);
    async function inspect(name: string, address: string, kind: string) {
      await page.getByRole("gridcell", { name, exact: true }).click();
      const inspector = page.locator("aside dl");
      assert.equal(
        await inspector
          .locator("div")
          .filter({ has: page.getByText("address", { exact: true }) })
          .locator("dd")
          .innerText(),
        address,
      );
      assert.equal(
        await inspector
          .locator("div")
          .filter({ has: page.getByText("kind", { exact: true }) })
          .locator("dd")
          .innerText(),
        kind,
      );
    }
    await inspect("Coffee", "A1", "text");
    await button("Orders").click();
    await inspect("17", "B2", "number");
    await inspect("=B2*2", "C2", "formula");
    await page.locator("input[type=file]").setInputFiles({
      name: "broken.xlsx",
      mimeType: "application/octet-stream",
      buffer: Buffer.from("broken"),
    });
    await page.getByText(/Expected an unencrypted/).waitFor();
    await page.getByRole("gridcell", { name: "17", exact: true }).waitFor();
    await open("packages/xlsx/fixtures/typed-calc.xlsx");
    await inspect("Café", "A1", "text");
    await inspect("12", "C2", "number");
    await inspect("24", "D2", "formula");
    await button("Spare").click();
    assert.equal(await page.locator("td[aria-selected]").innerText(), "");
    assert.deepEqual(requests, []);
    assert.deepEqual(errors, []);
    console.log(
      "Offline XLSX import, edits, undo, original, data-only copy, reopen and failure recovery passed",
    );
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
