import { chromium } from "playwright";
import { preview } from "vite";
import assert from "node:assert/strict";
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43143 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    p.setDefaultTimeout(3000);
    await p.goto(server.resolvedUrls!.local[0] + "demos/collaboration/");
    const pane = (name: string) => p.getByRole("region", { name, exact: true });
    const button = (name: string) =>
      p.getByRole("button", { name, exact: true });
    const edit = async (name: string, n: number) => {
      const cell = pane(name).getByRole("button", { name: "C2", exact: true });
      await cell.dblclick();
      await pane(name).locator("td input").fill(String(n));
      await p.keyboard.press("Enter");
    };
    await pane("Sam").getByText("Revision 1").waitFor();
    await button("Pause deliveries").click();
    await edit("Sam", 4);
    await pane("Sam").getByText("Pending C2 · 4").waitFor();
    await edit("Jo", 6);
    await button("Deliver newest first").click();
    await pane("Jo")
      .getByText("Conflict at C2 · yours 6 · current 4")
      .waitFor();
    await pane("Jo").getByText("Keep mine").click();
    await button("Resume deliveries").click();
    await button("Repeat last delivery").click();
    for (const name of ["Sam", "Jo"]) {
      await pane(name).getByText("Revision 3").waitFor();
      assert.equal(
        await pane(name)
          .getByRole("button", { name: "C2", exact: true })
          .innerText(),
        "6",
      );
    }
    await pane("Sam").getByRole("button", { name: "C3", exact: true }).click();
    await pane("Jo").getByText("Sam selected C3").waitFor();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
