import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import type { Page } from "playwright";
import { unzipSync, strFromU8, strToU8, zipSync } from "fflate";
import { copyFile } from "node:fs/promises";
import { join } from "node:path";
import { manyRelationships } from "../../packages/xlsx/inspection-sample.js";

/** Open the same inspection UI from the worksheet or the focused example. */
export async function inspectSource(page: Page, name = "dialect-strict") {
  const catalog = name === "calc-catalog";
  const zip = await readFile("packages/xlsx/fixtures/" + name + ".xlsx");
  const open = page.getByRole("button", { name: "Inspect file", exact: true });
  await open.click();
  const dialog = page.getByRole("dialog", { name: "File contents" });
  const search = dialog.getByRole("searchbox", { name: "Find a part" });
  await search.waitFor();
  assert.match(
    await dialog.innerText(),
    catalog ? /11 parts · 8 connections/ : /7 parts · 4 connections/,
  );
  await dialog
    .getByRole("heading", { name: "xl/workbook.xml", exact: true })
    .waitFor();
  const pane = dialog.getByRole("region", { name: "Part details" });
  assert(
    await pane.evaluate((el) => {
      const title = el.querySelector("h3")!;
      return (
        getComputedStyle(title).textTransform === "none" &&
        el.querySelector("dl")!.clientWidth > el.clientWidth * 0.75
      );
    }),
    "part labels retain their case and use the details column",
  );
  const select = dialog.getByRole("combobox", { name: "Show parts" });
  await select.selectOption("cells");
  const list = dialog.getByRole("list", { name: "File parts" });
  assert.equal(await list.getByRole("button").count(), 4);
  await search.fill("SHEET1");
  assert.equal(await list.getByRole("button").count(), 1);
  const part = "xl/worksheets/sheet1.xml";
  await dialog.getByRole("heading", { name: part, exact: true }).waitFor();
  const digest = createHash("sha256")
    .update(unzipSync(zip)[part])
    .digest("hex");
  await dialog.getByText(digest, { exact: true }).waitFor();
  if (catalog) {
    await dialog
      .getByText("External hyperlink omitted", { exact: true })
      .waitFor();
    assert(
      !(await dialog.evaluate((el) => el.outerHTML)).includes(
        "example.invalid",
      ),
    );
  }
  assert.equal(await dialog.locator("a").count(), 0);
  assert(await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth + 1));
  const parent = dialog.getByRole("button", {
    name: "Go to xl/workbook.xml",
    exact: true,
  });
  await parent.focus();
  await parent.press("Enter");
  await dialog
    .getByRole("heading", { name: "xl/workbook.xml", exact: true })
    .waitFor();
  assert.equal(
    await page.evaluate(() => document.activeElement?.textContent),
    "xl/workbook.xml",
    "following a connection must keep focus on the new part",
  );
  assert.equal(await select.inputValue(), "all");
  assert.equal(await search.inputValue(), "");
  await select.selectOption("structure");
  assert.equal(await list.getByRole("button").count(), catalog ? 4 : 3);
  await search.fill("missing");
  await dialog.getByText("No matching parts", { exact: true }).waitFor();
  await page.keyboard.press("Escape");
  await dialog.waitFor({ state: "detached" });
  assert(await open.evaluate((el) => el === document.activeElement));
}

/** Terminate a deliberately pending inspection without touching the imported
 * workbook. The next click must create a working worker while still offline. */
export async function cancelInspection(page: Page) {
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  await page.evaluate(() => {
    const previous = Worker.prototype.postMessage;
    Worker.prototype.postMessage = function () {
      Worker.prototype.postMessage = previous;
    };
  });
  await button("Inspect file").click();
  await button("Cancel inspection").click();
  await page
    .getByRole("dialog", { name: "File contents" })
    .waitFor({ state: "detached" });
  assert(
    await button("Inspect file").evaluate(
      (el) => el === document.activeElement,
    ),
  );
}

export async function inspectCatalog(page: Page) {
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  const source = await readFile("packages/xlsx/fixtures/calc-catalog.xlsx");
  const open = (buffer: Uint8Array) =>
    page.locator("input[type=file]").setInputFiles({
      name: "catalog.xlsx",
      mimeType: "application/octet-stream",
      buffer: Buffer.from(buffer),
    });
  const download = async (name: string) => {
    const [file] = await Promise.all([
      page.waitForEvent("download"),
      button(name).click(),
    ]);
    return file.path();
  };
  await open(source);
  await button("Catalog").waitFor();
  await page
    .getByText("Worksheet hyperlinks are omitted.", { exact: true })
    .waitFor();
  await inspectSource(page, "calc-catalog");
  const cell = page.locator("td").filter({ hasText: /^5$/ }).first();
  await cell.dblclick();
  const inline = page.getByRole("textbox", { name: "Edit cell", exact: true });
  await inline.fill("14");
  await inline.press("Enter");
  assert.deepEqual(await readFile(await download("Download original")), source);
  await button("Download data-only copy").click();
  const copy = await download("Confirm download");
  const parts = unzipSync(await readFile(copy));
  assert(
    !Object.values(parts).some((part) =>
      strFromU8(part).includes("example.invalid"),
    ),
  );
  assert(!parts["xl/worksheets/_rels/sheet1.xml.rels"]);
  if (process.env.DATTUM_OUTPUT)
    await copyFile(copy, join(process.env.DATTUM_OUTPUT, "catalog-copy.xlsx"));
  // An independent marker without any signature data must still prevent a copy.
  const signed = unzipSync(source);
  const manifest = "[Content_Types].xml";
  signed[manifest] = strToU8(
    strFromU8(signed[manifest]).replace(
      "</Types>",
      '<Override PartName="/other/renamed.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>',
    ),
  );
  signed["other/renamed.xml"] = new Uint8Array();
  const marked = zipSync(signed);
  await open(marked);
  await page.getByText(/signature markers require the original/).waitFor();
  assert(await button("Download data-only copy").isDisabled());
  assert.deepEqual(
    await readFile(await download("Download original")),
    Buffer.from(marked),
  );
  await button("Inspect file").click();
  await page.getByText("12 parts · 8 connections", { exact: true }).waitFor();
  await page
    .getByText("Signature markers found. Save the original to keep them.", {
      exact: true,
    })
    .waitFor();
  await page.keyboard.press("Escape");
}

export async function inspectAtScale(page: Page) {
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  const sample = await readFile("packages/xlsx/fixtures/dialect-strict.xlsx");
  await page.locator("input[type=file]").setInputFiles({
    name: "many.xlsx",
    mimeType: "application/octet-stream",
    buffer: Buffer.from(manyRelationships(sample)),
  });
  await button("Orders").waitFor();
  await button("Inspect file").click();
  const dialog = page.getByRole("dialog", { name: "File contents" });
  const search = dialog.getByRole("searchbox", { name: "Find a part" });
  await search.waitFor();
  const list = dialog.getByRole("list", { name: "File parts" });
  assert.equal(await list.getByRole("button").count(), 20);
  await button("Next parts").click();
  await list.getByText("extras/item13.bin", { exact: true }).waitFor();
  const previous = button("Previous parts");
  await previous.focus();
  await previous.press("Enter");
  await list.getByText("xl/workbook.xml", { exact: true }).waitFor();
  assert(
    await previous.evaluate((el) => el === document.activeElement),
    "retain focus at the first page of parts",
  );
  await search.fill("item4088.bin");
  await dialog.getByRole("heading", { name: "extras/item4088.bin" }).waitFor();
  const next = button("Next incoming connections");
  await next.focus();
  for (let i = 0; i < 3; i++) await page.keyboard.press("Enter");
  assert(await next.isDisabled());
  assert(
    await next.evaluate((el) => el === document.activeElement),
    "retain focus on the last page of connections",
  );
  await next.scrollIntoViewIfNeeded();
  await page.keyboard.press("Shift+Tab");
  await page.keyboard.press("Enter");
  const back = button("Previous incoming connections");
  assert(
    await back.evaluate((el) => {
      const rect = el.getBoundingClientRect();
      const middle = document.elementFromPoint(
        rect.x + rect.width / 2,
        rect.y + rect.height / 2,
      );
      return document.activeElement === el && el.contains(middle);
    }),
    "keep the active connection pager in view when the page grows",
  );
  assert.equal(await list.getByRole("button").count(), 1);
  assert(await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth + 1));
  await button("Close file contents").click();
}
