import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";
import { examplesByRoute, routes } from "./src/routes.js";

/** Only the document and its presenter cross routes. Each example owns its data. */
export async function exerciseDeveloperRoutes(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const p = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 730 },
      hasTouch: touch,
    });
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    p.setDefaultTimeout(4500);
    try {
      await p.goto(new URL("#developer-demos", base).href);
      const heading = p.locator("h2#developer-demos:focus");
      const visibleHeading = async () => {
        await heading.waitFor();
        // Wait until history has restored its scroll position, then verify
        // that keyboard users can actually see the focused heading.
        assert(
          await heading.evaluate(async (el) => {
            await new Promise<void>((resolve) =>
              requestAnimationFrame(() =>
                requestAnimationFrame(() => resolve()),
              ),
            );
            const rect = el.getBoundingClientRect();
            return rect.top >= 0 && rect.bottom <= innerHeight;
          }),
          "The developer heading must stay on screen after Back",
        );
      };
      await visibleHeading();
      const link = (name: string) => p.getByRole("link", { name, exact: true });
      const back = link("Return to Spreadsheet");
      const { cell, menu, enter, action } = controls(p);
      const demos = () => fileAction(p, "Developer demos");
      await p.evaluate(() => window.scrollTo(0, 0));
      await p.evaluate(() => {
        location.hash = "";
      });
      await p.locator("main:focus").waitFor();
      await p.goBack();
      await visibleHeading();
      await p.keyboard.press("Tab");
      assert.equal(
        await p.locator(":focus").getAttribute("href"),
        "/demos/data-grid/",
      );
      await link("Spreadsheet").click();
      await cell("C2").waitFor();
      await p.goBack();
      await visibleHeading();
      await p.goForward();
      await enter("C2", "4");
      await menu("Edit").click();
      await menu("Review changes").click();
      await p.getByRole("checkbox", { name: "Mark changed cells" }).check();
      await p.keyboard.press("Escape");
      await menu("View").click();
      await p.getByRole("menuitemcheckbox", { name: "Formula bar" }).click();
      await cell("C3").dblclick();
      await p.locator("td textarea").fill("42");
      await p.context().setOffline(true);
      for (const route of routes.filter(
        (key) => examplesByRoute[key].audience === "developer",
      )) {
        const example = examplesByRoute[route];
        await p.keyboard.press("F10");
        await menu("File").press("ArrowDown");
        await menu("Developer demos").press("Enter");
        await heading.waitFor();
        assert.equal(new URL(p.url()).hash, "#developer-demos");
        await link(example.title).press("Enter");
        await back.waitFor();
        assert.equal(new URL(p.url()).pathname, example.path);
        assert(
          await back.evaluate(
            (el) => el.getBoundingClientRect().right <= innerWidth,
          ),
        );
        if (route === "table") {
          const first = p.getByRole("gridcell", {
            name: "Table lamp",
            exact: true,
          });
          await first.dblclick();
          await p.locator("td textarea").fill("Independent");
          await p.keyboard.press("Enter");
          await p.getByText("Independent", { exact: true }).first().waitFor();
          await p.goBack();
          await heading.waitFor();
          await p.goForward();
          await back.waitFor();
        }
        await back.press("Enter");
        await p.locator("textarea:focus").waitFor();
        assert.equal(await p.locator("textarea:focus").inputValue(), "42");
        assert.equal(await cell("E10").innerText(), "$99.00");
        assert(
          await cell("C2").evaluate((el) => el.hasAttribute("data-dirty")),
        );
        assert.equal(
          await p.getByLabel("Cell value", { exact: true }).inputValue(),
          "42",
        );
      }
      await p.keyboard.press("Escape");
      await action("Undo").click();
      assert.equal(await cell("E10").innerText(), "$90.00");
      await cell("H1").click();
      await cell("H1").evaluate((td) => {
        const data = new DataTransfer();
        data.setData("text/plain", "Proposed");
        td.dispatchEvent(
          new ClipboardEvent("paste", {
            clipboardData: data,
            bubbles: true,
            cancelable: true,
          }),
        );
      });
      await demos();
      await link(examplesByRoute.formulas.title).click();
      if (touch) await back.tap();
      else await back.click();
      await p
        .getByRole("button", { name: "Confirm paste", exact: true })
        .click();
      assert.equal(await cell("H1").innerText(), "Proposed");
      await p.context().setOffline(false);
      await imported(p);
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

/** Deliver the asynchronous worker response while a separate demo is active. */
async function imported(p: Page) {
  const { cell } = controls(p);
  const [picker] = await Promise.all([
    p.waitForEvent("filechooser"),
    fileAction(p, "Open XLSX"),
  ]);
  await p.locator("input[type=file]").evaluate((input) => {
    input.addEventListener(
      "change",
      () => {
        const file = (input as HTMLInputElement).files![0];
        const wait = new Promise<void>((resolve) =>
          document.addEventListener("read-now", () => resolve(), {
            once: true,
          }),
        );
        file.arrayBuffer = async () => {
          await wait;
          return Blob.prototype.arrayBuffer.call(file);
        };
      },
      { capture: true, once: true },
    );
  });
  await picker.setFiles("packages/xlsx/fixtures/stock.xlsx");
  await p.getByRole("button", { name: "Cancel import" }).waitFor();
  const input = await p.locator("input[type=file]").elementHandle();
  await fileAction(p, "Developer demos");
  await p
    .getByRole("link", { name: examplesByRoute.table.title, exact: true })
    .click();
  // A native picker may finish after the input has left the tree.
  // Its late selection must not supersede the genuine read.
  assert(input);
  await input.evaluate((el) => {
    const field = el as HTMLInputElement;
    if (field.isConnected) throw Error("Expected a detached file picker");
    const data = new DataTransfer();
    data.items.add(new File([""], "late.xlsx"));
    field.files = data.files;
    field.dispatchEvent(new Event("change", { bubbles: true }));
  });
  await input.dispose();
  const finished = p
    .waitForEvent("worker")
    .then((worker) => worker.waitForEvent("close", { timeout: 4500 }));
  await p.evaluate(() => document.dispatchEvent(new Event("read-now")));
  await finished;
  const back = p.getByRole("link", {
    name: "Return to Spreadsheet",
    exact: true,
  });
  await back.click();
  await p.getByText("stock.xlsx is ready.").waitFor();
  assert.equal(await cell("H1").innerText(), "Proposed");
  await p.getByRole("button", { name: "Switch workbook" }).click();
  await p.getByRole("button", { name: "Orders", exact: true }).waitFor();
  await fileAction(p, "Developer demos");
  await p
    .getByRole("link", { name: examplesByRoute.strict.title, exact: true })
    .click();
  await back.click();
  await p.getByRole("button", { name: "Orders", exact: true }).waitFor();
  await fileAction(p, "Switch to Sales workbook");
  assert.equal(await cell("H1").innerText(), "Proposed");
}
