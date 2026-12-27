import { readFile } from "node:fs/promises";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import assert from "node:assert/strict";
import type { Page } from "playwright";

function controls(p: Page) {
  const pane = p.getByRole("complementary");
  const button = (name: string) => p.getByRole("button", { name, exact: true });
  const field = (name: string) => pane.getByLabel(name, { exact: true });
  const cell = (at: string) =>
    p.locator(
      'td[data-column="' +
        (at.charCodeAt(0) - 65) +
        '"][data-row="' +
        (Number(at.slice(1)) - 1) +
        '"]',
    );
  const data = async (name = "Pivot table") => {
    for (const label of ["Data", name])
      await p.getByRole("menuitem", { name: label, exact: true }).click();
  };
  const change = async (at: string, text: string) => {
    await cell(at).click();
    await p.keyboard.type(text);
    assert(await button("Refresh").isDisabled());
    await p.keyboard.press("Enter");
    await pane
      .getByText(/Source changed/)
      .first()
      .waitFor();
  };
  return { button, pane, cell, field, data, change };
}

/** Test the full source, a live formula change, a typed filter and a named table. */
export async function exerciseSalesPivot(p: Page) {
  const { button, field, pane, cell, data, change } = controls(p);
  await cell("G2").click();
  await data();
  assert.equal(await field("Source range").inputValue(), "A1:G9");
  await button("Create pivot table").click();
  await button("Grand total · $90.00").waitFor();
  await pane.locator("h3:focus").waitFor();
  assert(
    await cell("G2").evaluate((el) => {
      const sheet = el.closest(".workspace-sheet")!.getBoundingClientRect();
      const cell = el.getBoundingClientRect();
      return cell.right <= sheet.right + 1 && cell.left >= sheet.left;
    }),
    "Keep the selected cell in view after making room for the report",
  );
  assert(
    await pane
      .getByRole("region", { name: "Pivot results" })
      .evaluate(
        (el) => el.clientWidth < 350 || el.scrollWidth === el.clientWidth,
      ),
    "The sample should fit on a 375px phone",
  );
  await button("East · Tea · $9.00").click();
  await button("Go to row 2").click();
  assert.equal(await cell("A2").getAttribute("aria-selected"), "true");
  assert(await cell("G2").evaluate((el) => el === document.activeElement));
  await change("C2", "4");
  assert(await button("Grand total · $90.00").isDisabled());
  await button("Refresh").click();
  await button("Grand total · $99.00").waitFor();
  await button("Undo").click();
  await pane
    .getByText(/Source changed/)
    .first()
    .waitFor();
  await button("Refresh").press("Enter");
  await button("Grand total · $90.00").waitFor();
  await button("Fields").click();
  await field("Rows").selectOption("Product");
  await button("Apply fields").click();
  assert.match(await pane.getByRole("alert").innerText(), /distinct/);
  await field("Columns").selectOption("Region");
  await field("Filter field").selectOption("Product");
  await field("Filter value").selectOption({ label: "Tea" });
  await button("Apply fields").click();
  await button("Grand total · $40.50").waitFor();
  await button("Fields").click();
  await field("Summarize by").selectOption("count");
  await field("Filter value").selectOption({ label: "Juice" });
  await button("Apply fields").click();
  await button("Grand total · 1").waitFor();
  await change("B9", "Herbal");
  await button("Refresh").click();
  await pane.getByText(/No matching rows/).waitFor();
  await button("Undo").click();
  await button("Refresh").click();
  await button("Grand total · 1").waitFor();
  await button("Inventory").click();
  assert.equal(await field("Source range").inputValue(), "A1:E5");
  await button("Sales").click();
  await button("Close pivot table").click();
  await cell("C2").click();
  await data("Create table");
  await field("Table name").fill("Orders");
  await button("Review table").click();
  await button("Create table").click();
  await data();
  await field("Pivot source").selectOption("Orders");
  await button("Create pivot table").click();
  await button("Change source").click();
  await pane.locator("select:focus").waitFor();
  assert.equal(await field("Pivot source").inputValue(), "Orders");
  await p.keyboard.press("Escape");
  assert.equal(await pane.count(), 0);
  await data();
  await field("Pivot source").selectOption("Orders");
  await button("Create pivot table").click();
  // The local view has no native report. Keep its source in either file.
  await pane
    .getByText(
      "XLSX downloads include the source, without this local report.",
      { exact: true },
    )
    .waitFor();
  for (const [command, dialect] of [
    ["Download XLSX", "transitional"],
    ["Download Strict XLSX", "strict"],
  ] as const) {
    const download = p.waitForEvent("download");
    for (const name of ["File", command])
      await p.getByRole("menuitem", { name, exact: true }).click();
    const file = await download;
    const bytes = await readFile(await file.path());
    const opened = await decodeXlsx(bytes);
    assert.equal(opened.dialect, dialect);
    assert.equal(opened.pivot, undefined);
    assert.equal(opened.workbook.sheets.length, 2);
    assert.equal(opened.workbook.tables?.[0]?.name, "Orders");
    assert(!bytes.includes("xl/pivotTables/"));
    assert(!bytes.includes("xl/pivotCache/"));
    if (process.env.DATTAM_OUTPUT)
      await file.saveAs(
        process.env.DATTAM_OUTPUT +
          (dialect === "strict"
            ? "/local-report-strict.xlsx"
            : "/local-report.xlsx"),
      );
  }
  await button("Grand total · $90.00").click();
  await button("Go to row 9").click();
  assert.equal(await cell("A9").getAttribute("aria-selected"), "true");
  assert(await cell("E9").evaluate((el) => el === document.activeElement));
  await button("Undo").click();
  await button("Refresh").click();
  assert.match(await pane.getByRole("alert").innerText(), /source|reopen/i);
  await button("Change source").click();
  await field("Source range").press("Escape");
  assert.equal(await pane.count(), 0);
  assert.equal(await p.locator("td:focus").count(), 1);
}

/** On an empty sheet, check a selected area, bounded matrix and late detail page. */
export async function exerciseBlankPivot(p: Page) {
  const { button, field, pane, cell, data, change } = controls(p);
  await cell("B2").click();
  await cell("B2").evaluate((td) => {
    const clip = new DataTransfer();
    clip.setData(
      "text/plain",
      [
        "Team\tOrder\tAmount",
        ...Array.from({ length: 25 }, (_, i) =>
          [
            i ? "Group " + i : "AReallyLongRegionNameWithoutAnySpacesAtAll",
            "Item " +
              (i % 7) +
              " shipped during the last quarter from the primary warehouse to destinations in the north and along the coast",
            i + 1,
          ].join("\t"),
        ),
      ].join("\n"),
    );
    td.dispatchEvent(
      new ClipboardEvent("paste", {
        bubbles: true,
        cancelable: true,
        clipboardData: clip,
      }),
    );
  });
  await button("Confirm paste").click();
  await cell("B2").click();
  await cell("D27").click({ modifiers: ["Shift"] });
  await data();
  assert.equal(await field("Source range").inputValue(), "B2:D27");
  await field("Source range").fill("B2:C27");
  await button("Create pivot table").click();
  assert.match(await pane.getByRole("alert").innerText(), /three/);
  await field("Source range").fill("B2:D27");
  await button("Create pivot table").click();
  await button("Grand total · 325").waitFor();
  const fits = async () =>
    assert(
      await pane
        .getByText("AReallyLongRegionNameWithoutAnySpacesAtAll", {
          exact: true,
        })
        .evaluate((el) => el.scrollWidth <= el.clientWidth),
      "Wrap the long label within the cell",
    );
  await fits();
  // A wrapped header must leave the numeric results reachable on a phone.
  await button("Grand total · 325").click();
  await button("Back to report").click();
  await button("Next rows").click();
  await button("Next columns").press("Enter");
  const checkFocus = await button("Previous columns").evaluate(
    (el) => document.activeElement === el,
  );
  await button("Fields").click();
  await pane.getByRole("button", { name: "Cancel", exact: true }).click();
  const samePage = await pane
    .getByText("11–20 of 25 rows", { exact: true })
    .count();
  assert.deepEqual({ checkFocus, samePage }, { checkFocus: true, samePage: 1 });
  await button("Grand total · 325").click();
  await button("Back to report").click();
  await pane.getByText("11–20 of 25 rows", { exact: true }).waitFor();
  await pane
    .getByText(/^Item 6 shipped/)
    .first()
    .waitFor();
  await button("Grand total · 325").click();
  await fits();
  assert.equal(
    await pane.getByRole("button", { name: /^Go to row / }).count(),
    20,
  );
  await button("Next records").click();
  assert.equal(
    await pane.getByRole("button", { name: /^Go to row / }).count(),
    5,
  );
  await button("Go to row 27").click();
  assert.equal(await cell("B27").getAttribute("aria-selected"), "true");
  assert(await cell("D27").evaluate((e) => e === document.activeElement));
  await change("D27", "5");
  await button("Refresh").click();
  await button("Grand total · 305").waitFor();
  await button("Close pivot table").click();
  await button("Undo").click();
  await button("Undo").click();
  assert.equal(await cell("B2").innerText(), "");
}
