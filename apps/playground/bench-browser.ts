import { chromium } from "playwright";
import { preview } from "vite";
import { readFile, writeFile } from "node:fs/promises";
import { browserOptions, verifyReport } from "./src/bench/browser-options.ts";

const options = browserOptions(process.argv.slice(2));
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43127 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
  });
  try {
    const page = await browser.newPage({
      viewport: { width: 1250, height: 800 },
    });
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    await page.goto(server.resolvedUrls!.local[0]);
    await button("Benchmarks").click();
    await button("Presentation").click();
    await page.getByLabel("Path", { exact: true }).selectOption(options.path);
    await page.getByLabel("Preset").selectOption(options.preset);
    await button("Run comparison").click();
    await button("Download JSON").waitFor({ timeout: 180000 });
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      button("Download JSON").click(),
    ]);
    const json = await readFile(await download.path(), "utf8");
    if (options.out) await writeFile(options.out, json + "\n");
    else process.stdout.write(json + "\n");
    if (errors.length) throw errors[0];
    verifyReport(JSON.parse(json), options);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
