import { startExample } from "./example-mode.js";
import { readFile } from "node:fs/promises";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { readStoredCell } from "@dattum/core";
import { chromium } from "playwright";
import { preview } from "vite";
import assert from "node:assert/strict";
const { measure } = startExample("collaboration");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43143 },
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
    const opened = p.waitForEvent("popup");
    await button("Open guest window").click();
    const guest = await opened;
    guest.setDefaultTimeout(4000);
    guest.on("pageerror", (e) => errors.push(e));
    const action = (name: string) =>
      guest.getByRole("button", { name, exact: true }).click();
    await guest.getByText("Current C2 · 6").waitFor();
    await action("Disconnect");
    await guest.getByLabel("New units").fill("7");
    await action("Save C2");
    await edit("Sam", 8);
    await guest.reload();
    await guest.getByText("Pending C2 · 7").waitFor();
    await action("Reconnect");
    await guest.getByText("Conflict at C2 · yours 7 · current 8").waitFor();
    await action("Keep mine");
    await guest.getByText("Current C2 · 7").waitFor();
    await action("Undo my edit");
    await pane("Sam")
      .getByRole("button", { name: "C2", exact: true })
      .filter({ hasText: "8" })
      .waitFor();
    await button("Block guest edits").click();
    await guest.getByLabel("New units").fill("9");
    await action("Save C2");
    await guest.getByText("Write denied").waitFor();
    await action("Use current");
    await button("Allow guest edits").click();
    await guest.getByLabel("New units").fill("10");
    await edit("Sam", 11);
    await guest.getByText("Current C2 · 11").waitFor();
    await action("Save C2");
    await guest.getByText("Conflict at C2 · yours 10 · current 11").waitFor();
    await button("Reset").click();
    await guest.getByText("Session ended", { exact: true }).waitFor();
    await guest.reload();
    await guest.getByText("Session ended", { exact: true }).waitFor();
    await guest.close();
    if (measure) {
      await button("Measure replay").click();
      await p.getByText("500 accepted edits", { exact: false }).waitFor();
      console.log(await p.locator("output").innerText());
    } else {
      assert.equal(await p.locator("output").innerText(), "");
    }
    await button("Preview correction").click();
    await edit("Sam", 6);
    await button("Approve correction").click();
    await p.getByText("Proposal stale. Preview again.").waitFor();
    await button("Preview correction").click();
    await button("Approve correction").click();
    await button("Refresh reports").click();
    for (const name of ["Sam", "Jo"])
      await pane(name).getByText("E2 $18.00 · Grand total $49.50").waitFor();
    await pane("Sam").getByRole("button", { name: "C3", exact: true }).click();
    await pane("Jo").getByRole("button", { name: "Sort Units" }).click();
    await pane("Jo").getByRole("separator").first().press("ArrowRight");
    assert.equal(
      await pane("Jo")
        .locator('td[data-peers="Sam"] button')
        .getAttribute("aria-label"),
      "C3",
    );
    const downloaded = p.waitForEvent("download");
    await button("Download shared report").click();
    const file = await downloaded;
    assert.equal(file.suggestedFilename(), "sales-r3.xlsx");
    const parsed = await decodeXlsx(
      new Uint8Array(await readFile(await file.path())),
    );
    assert(parsed.pivot);
    assert.equal(
      readStoredCell(parsed.workbook.sheets[1], { row: 4, column: 3 }),
      49.5,
    );
    await button("Try incompatible engine").click();
    await p.getByText(/Different workbook, epoch or engine settings/).waitFor();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
