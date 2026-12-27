import assert from "node:assert/strict";
import { chromium, type Locator } from "playwright";
import { preview } from "vite";
import { startExample } from "./example-mode.js";

const { measure, url } = startExample("grid");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43127 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const p = await browser.newPage({ viewport: { width: 1250, height: 800 } });
    p.setDefaultTimeout(5000);
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    await p.goto(url ?? server.resolvedUrls!.local[0]);
    const b = (name: string) => p.getByRole("button", { name, exact: true });
    async function openDemo(name: string) {
      if (new URL(p.url()).pathname !== "/")
        await p.getByRole("link", { name: "All playgrounds" }).click();
      await p.getByRole("link", { name, exact: true }).click();
    }
    const table = p.locator("table.dattum").first();
    const td = (i: number, j: number) =>
      table.locator("tbody tr").nth(i).locator("td").nth(j);
    const point = async (el: Locator): Promise<[number, number]> => {
      const r = await el.boundingBox();
      assert(r);
      return [r.x + r.width / 2, r.y + r.height / 2];
    };
    const drag = async (a: Locator, c: Locator) => {
      await p.mouse.move(...(await point(a)));
      await p.mouse.down();
      await p.mouse.move(...(await point(c)), { steps: 8 });
      await p.mouse.up();
    };
    const count = () => table.locator('td[aria-selected="true"]').count();
    for (const name of [
      "Paste a range",
      "Open an XLSX file",
      "Data grid",
      "Strict",
    ]) {
      await openDemo(name);
      const n = name === "Strict" ? 1 : 3;
      await drag(td(0, 0), td(n, 3));
      assert.equal(await count(), (n + 1) * 4, name);
      assert.equal(await p.evaluate(() => getSelection()?.toString()), "");
      if (n > 1) {
        assert.deepEqual(
          await td(1, 1).evaluate((e) => [
            getComputedStyle(e).outlineStyle,
            e.dataset.edges,
          ]),
          ["none", ""],
        );
      }
      await drag(td(n, 3), td(0, 0));
      assert.equal(await count(), (n + 1) * 4, name + " reverse");
      await td(0, 0).click();
      assert.equal(await count(), 1);
      await p.keyboard.press("Shift+ArrowRight");
      assert.equal(await count(), 2);
      await p.mouse.move(...(await point(td(0, 0))));
      await p.mouse.down();
      await p.mouse.move(...(await point(td(1, 2))));
      await p.keyboard.press("Escape");
      await p.mouse.move(...(await point(td(0, 0))));
      await p.mouse.up();
      assert.equal(await count(), 6);
    }
    await td(0, 1).click();
    const stock = p
      .locator(".dattum-records")
      .getByRole("textbox", { name: "Stock", exact: true });
    await stock.fill("pending");
    await drag(td(0, 0), td(1, 3));
    assert.equal(await stock.inputValue(), "pending");
    await stock.press("Escape");
    const rate = table.locator('td[data-id="p1"][data-field="rate"]');
    const order = () => table.locator('td[data-field="rate"]').allInnerTexts();
    assert.deepEqual(await order(), ["12.5%", "5.0%", "100.0%", ""]);
    const recordHost = p.getByLabel("Record host");
    const formatRate = p.getByLabel("Rate display");
    assert.equal(
      await formatRate.evaluate((e) => getComputedStyle(e).paddingInlineEnd),
      "32px",
    );
    const records = p.locator(".dattum-records");
    const raw = records.getByRole("textbox", { name: "Rate", exact: true });
    await rate.click();
    assert.equal(await raw.inputValue(), "0.125");
    await formatRate.selectOption("general");
    assert.equal(await rate.innerText(), "0.125");
    await recordHost.selectOption("js");
    await formatRate.selectOption("percent");
    assert.equal(await rate.innerText(), "12.5%");
    assert.equal(
      await table.locator('td[data-id="p1"][data-field="stock"]').innerText(),
      "10",
    );
    const sortRate = table.locator('button[data-sort="rate"]');
    await sortRate.click();
    assert.deepEqual(await order(), ["5.0%", "12.5%", "100.0%", ""]);
    assert.equal(await rate.getAttribute("tabindex"), "0");
    await sortRate.press("Enter");
    assert.deepEqual(await order(), ["100.0%", "12.5%", "5.0%", ""]);
    await sortRate.press("Enter");
    assert.deepEqual(await order(), ["12.5%", "5.0%", "100.0%", ""]);
    await recordHost.selectOption("react");
    await p.getByText("Stored values · revision 0", { exact: true }).waitFor();
    assert.equal(await table.locator("td[data-dirty]").count(), 0);
    await raw.fill("12.5%");
    await raw.press("Enter");
    assert.match(await records.getByRole("alert").innerText(), /invalidText/);
    assert.equal(await raw.inputValue(), "12.5%");
    await raw.fill("0.13");
    await raw.press("Enter");
    assert.equal(await rate.innerText(), "13.0%");
    assert.equal(await raw.inputValue(), "0.13");
    await table.locator("td[data-dirty]").waitFor();
    await records.getByRole("button", { name: "Undo", exact: true }).click();
    assert.equal(await rate.innerText(), "12.5%");
    await p.getByText("JavaScript formatters", { exact: true }).click();
    const display = p.getByRole("combobox", { name: "Stock display" });
    const value = table.locator('td[data-id="p1"][data-field="stock"]');
    await display.selectOption("units");
    assert.equal(await value.innerText(), "10 units");
    await p.getByLabel("Override p1").check();
    await b("Sort stock").click();
    await p.getByLabel("Record host").selectOption("js");
    assert.equal(await value.innerText(), "Reserved · 10");
    await p.getByLabel("Override p1").uncheck();
    await display.selectOption("markup");
    assert.equal(await value.innerText(), "<b>10</b>");
    assert.equal(await value.locator("b").count(), 0);
    await display.selectOption("throw");
    assert.equal(await value.innerText(), "10");
    await p.getByText(/callback-failed/).waitFor();
    await display.selectOption("currency");
    assert.equal(await value.innerText(), "$10.00");
    await p.getByLabel("Format locale").selectOption("de-DE");
    assert.match(await value.innerText(), /10,00/);
    assert.match(await rate.innerText(), /^12,5\s%$/);
    await display.selectOption("default");
    assert.equal(await value.innerText(), "10");
    assert.equal(await table.locator("td[data-dirty]").count(), 0);

    await openDemo("Paste a range");
    await p.getByText("Developer details", { exact: true }).click();
    const host = p.getByLabel("Host", { exact: true });
    const marks = () => table.locator("td[data-dirty]").count();
    await td(1, 1).click();
    await b("Restock +10").click();
    assert.equal(await marks(), 1);
    await b("Start save").click();
    await b("Restock +10").click();
    await b("Finish save").click();
    assert.equal(await marks(), 1);
    await b("Undo").click();
    assert.equal(await marks(), 0);
    await b("Undo").click();
    await b("Start save").click();
    await b("Fail save").click();
    assert.equal(await marks(), 1);
    await p.getByLabel("Show dirty markers").uncheck();
    assert.equal(await marks(), 0);
    await p.getByLabel("Show dirty markers").check();
    await host.selectOption("js");
    assert.equal(await marks(), 1);
    await b("Start save").click();
    await b("Finish save").click();
    await host.selectOption("react");
    assert.equal(await marks(), 0);
    assert.equal(
      await host.evaluate((e) => getComputedStyle(e).paddingInlineEnd),
      "32px",
    );
    const arrow = await host.evaluate((e) => {
      const style = getComputedStyle(e);
      return [
        style.backgroundImage,
        style.backgroundSize,
        style.backgroundPosition,
      ];
    });
    assert.match(arrow[0], /svg/);
    assert.equal(arrow[1], "24px auto");
    assert.match(arrow[2], /100% - 4px/);
    await host.evaluate((e) => e.setAttribute("dir", "rtl"));
    assert.match(
      await host.evaluate((e) => getComputedStyle(e).backgroundPosition),
      /^4px/,
    );
    await p.emulateMedia({ forcedColors: "active" });
    assert.equal(
      await host.evaluate((e) => getComputedStyle(e).appearance),
      "auto",
    );
    await p.emulateMedia({ forcedColors: "none" });
    await td(2, 2).click();
    await td(1, 1).click({ modifiers: ["Shift"] });
    await p.getByText("Copy options", { exact: true }).click();
    await p.getByLabel("Copy format").selectOption("csv");
    await b("Preview copy").click();
    const preview = p.getByLabel("Copy preview");
    assert.equal(await preview.inputValue(), "24,4\n16,1");
    await p.evaluate(() =>
      Object.defineProperty(navigator, "clipboard", {
        value: undefined,
        configurable: true,
      }),
    );
    await b("Copy selection").click();
    await p.getByText(/manual copy/i).waitFor();
    await p.getByLabel("Copy format").selectOption("json");
    await p.getByLabel("Copy values").selectOption("raw");
    await b("Preview copy").click();
    await b("Read preview").click();
    await p.getByText(/2 rows read/).waitFor();
    await b("Clear preview").click();
    await p.evaluate(() =>
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: {
          writeText() {
            return new Promise<void>((resolve) =>
              window.addEventListener("finish-copy", () => resolve(), {
                once: true,
              }),
            );
          },
        },
      }),
    );
    await b("Copy selection").click();
    await td(1, 2).click();
    assert(await b("Copy selection").isDisabled());
    await p.evaluate(() => window.dispatchEvent(new Event("finish-copy")));
    await p.waitForFunction(() =>
      Array.from(document.querySelectorAll("button")).some(
        (b) => b.textContent === "Copy selection" && !b.disabled,
      ),
    );
    assert.equal(await preview.count(), 0);
    await p.getByText("Copy options", { exact: true }).click();
    const draft = table.locator("td textarea");
    for (const key of ["Shift+Enter", "Control+Enter", "Meta+Enter"]) {
      await td(1, 0).dblclick();
      await draft.press("End");
      await draft.press(key);
      assert.equal(await draft.inputValue(), "Lamp\n");
      await draft.press(process.platform === "darwin" ? "Meta+z" : "Control+z");
      assert.equal(await draft.inputValue(), "Lamp");
      await draft.press("Escape");
    }
    await td(1, 0).dblclick();
    await draft.press("End");
    await draft.press("Control+Enter");
    await p.keyboard.type("shade");
    await draft.press("Enter");
    await b("Undo").click();
    assert.equal(await td(1, 0).textContent(), "Lamp");
    await b("Redo").click();
    await td(1, 0).dblclick();
    assert.equal(await draft.inputValue(), "Lamp\nshade");
    await draft.press("Escape");
    await p.getByText("Sort worksheet rows", { exact: true }).click();
    const ordered = p.getByRole("table", { name: "Inventory in view order" });
    await ordered.getByRole("button", { name: "Stock", exact: true }).click();
    const first = ordered.locator("tbody tr").first();
    assert.match(await first.innerText(), /Mirror/);
    await first.locator("td button").nth(1).click();
    await p.getByLabel("Cell value").fill("55");
    await p.getByLabel("Cell value").press("Enter");
    assert.match(
      await ordered.locator("tbody tr").last().innerText(),
      /Mirror/,
    );
    await b("Source order").click();
    assert.equal(await td(3, 1).textContent(), "55");
    await openDemo("Data grid");
    const button = table.locator("thead button").first();
    await button.click();
    const next = await td(1, 0).innerText();
    await td(0, 0).dblclick();
    await p.locator("textarea:focus").fill("ZZZZZZZ");
    await td(1, 0).click();
    assert.equal(
      await table.locator("td[aria-selected=true]").innerText(),
      next,
    );
    await button.press("Enter");
    await button.press("Space");
    assert.equal(await table.locator("th[aria-sort]").count(), 0);
    await openDemo("Benchmarks");
    await b("Large sheets").click();
    for (const rows of measure ? ["50000", "100000"] : ["200"]) {
      await p.getByRole("combobox", { name: "Rows" }).selectOption(rows);
      assert.equal(await b("Run benchmark").isDisabled(), !measure);
      await b("Load sheet").click();
      const viewport = p.locator(".sheet-window");
      await viewport.scrollIntoViewIfNeeded();
      const col = table.getByRole("separator", {
        name: "Resize column A",
        exact: true,
      });
      const row = table.getByRole("separator", {
        name: "Resize row 1",
        exact: true,
      });
      const [x, y] = await point(col);
      await p.mouse.move(x, y);
      await p.mouse.down();
      await p.mouse.move(x + 50, y, { steps: 4 });
      await p.waitForFunction(
        () =>
          document
            .querySelector(".sheet-window tbody td")
            ?.getBoundingClientRect().width === 200,
      );
      await p.mouse.up();
      await row.press("ArrowDown");
      const sized = async (width: number, height: number) => {
        const cell = await td(0, 0).boundingBox();
        assert(cell);
        assert.equal(cell.width, width);
        assert.equal(cell.height, height);
      };
      await sized(200, 44);
      await p.getByLabel("Go to cell").fill("AZ" + (Number(rows) - 1));
      await b("Go").click();
      await table.locator('td[tabindex="0"][data-column="51"]').waitFor();
      await p.getByLabel("Go to cell").fill("A1");
      await b("Go").click();
      await viewport.scrollIntoViewIfNeeded();
      await sized(200, 44);
      await col.dblclick();
      await sized(150, 44);
      await row.press("Home");
      await sized(150, 36);
      const box = await viewport.boundingBox();
      assert(box);
      await p.mouse.move(...(await point(td(0, 0))));
      await p.mouse.down();
      await p.mouse.move(box.x + box.width + 10, box.y + box.height + 10, {
        steps: 4,
      });
      await p.waitForFunction(() => {
        const el = document.querySelector(".sheet-window")!;
        return el.scrollTop > 600 && el.scrollLeft > 600;
      });
      await p.mouse.up();
      const range = await p.locator("[data-range]").innerText();
      assert.match(range, /Anchor A1/);
      assert(await b("Undo").isDisabled());
      const cells = await table.locator("td").count();
      assert(cells < 400);
      console.log(rows, range, cells, "mounted");
      await p.getByLabel("Go to cell").fill("BC" + (Number(rows) + 1));
      await b("Go").click();
      await p.keyboard.press("Shift+ArrowUp");
      await p.keyboard.press("Shift+ArrowLeft");
      assert.equal(await count(), 4);
      const field = p.getByLabel("Cell value");
      await field.fill("unsaved");
      const visible = table.locator('td[aria-selected="true"]');
      await drag(visible.first(), visible.last());
      assert.equal(await field.inputValue(), "unsaved");
      await field.press("Escape");
      assert.equal(await b("Download JSON").count(), 0);
    }
    await openDemo("Presence");
    const left = p.locator('[data-pane="Jo"]');
    const right = p.locator('[data-pane="Ari"]');
    const remote = left.locator("td[data-peers]");
    await right.locator("td").nth(4).click();
    assert.equal(await remote.count(), 0);
    await right.locator("td").nth(6).click();
    await left.locator('td[data-peers="Ari"]').waitFor();
    await left.locator("td").nth(5).dblclick();
    const privateDraft = left.locator("td textarea");
    await privateDraft.fill("local");
    await b("Simulate Lee").click();
    await left.locator('td[data-peers="Ari, Lee"]').waitFor();
    assert.equal(await privateDraft.inputValue(), "local");
    assert(await privateDraft.evaluate((el) => el === document.activeElement));
    await privateDraft.press("Escape");
    await b("Disconnect Ari").click();
    assert.equal(await left.locator('[data-peers*="Ari"]').count(), 0);
    await remote.first().waitFor({ state: "detached" });
    await b("Reconnect Ari").click();
    await right.locator("td").first().click();
    await left.locator("td").nth(20).click();
    await p.keyboard.press("ArrowDown");
    assert.equal(await remote.count(), 0);
    for (let i = 0; i < 5; i++) await p.keyboard.press("ArrowUp");
    await left.locator('td[data-peers="Ari"]').waitFor();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}
