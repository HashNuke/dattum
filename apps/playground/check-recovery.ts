import { chromium } from "playwright";
import { preview } from "vite";
import { checkRecovery } from "./packed-recovery.js";
import { exerciseRecovery } from "./recovery-scenario.js";

// Use the workspace packages for a focused run. test:packed runs the same
// worker checks after installation. test:contents covers the picker journey.
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43127 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
  });
  try {
    await checkRecovery(browser, process.cwd());
    await exerciseRecovery(browser, server.resolvedUrls!.local[0]);
    console.log("Desktop and narrow-screen import recovery passed");
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
