import { cpus, totalmem } from "node:os";
import { viewSchema } from "./src/bench/compare.ts";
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
    await page.getByRole("link", { name: "Benchmarks", exact: true }).click();
    if (options.scenario === "view.scroll") {
      await button("Large sheets").click();
      await page
        .getByRole("combobox", { name: "Rows" })
        .selectOption(options.rows);
      await page
        .getByLabel("Inspector", { exact: true })
        .setChecked(options.inspector === "on");
      await page.getByLabel("Preset").selectOption(options.preset);
      await button("Run benchmark").click();
    } else {
      await button("Presentation").click();
      await page.getByLabel("Path", { exact: true }).selectOption(options.path);
      await page.getByLabel("Preset").selectOption(options.preset);
      await button("Run comparison").click();
    }
    await button("Download JSON").waitFor({ timeout: 180000 });
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      button("Download JSON").click(),
    ]);
    let json = await readFile(await download.path(), "utf8");
    // Keep failed downloads for diagnosis, assigning host metadata only after verification.
    try {
      const data: unknown = JSON.parse(json);
      if (errors.length) throw errors[0];
      verifyReport(data, options);
      if (options.scenario === "view.scroll") {
        const report = viewSchema.parse(data);
        report.environment.cpu = cpus()[0]?.model ?? null;
        report.environment.memoryBytes = totalmem();
        report.source = "automation";
        json = JSON.stringify(report, null, 2);
      }
    } finally {
      if (options.out) await writeFile(options.out, json + "\n");
      else process.stdout.write(json + "\n");
    }
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
