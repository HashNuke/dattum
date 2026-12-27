import assert from "node:assert/strict";
import type { Locator, Page } from "playwright";
import { aggregate, unavailable } from "./inventory/external/assertions.js";
import { flatReport, stopped } from "./inventory/external/flat-summary.js";
import {
  summarizePairs,
  type SourceReport,
} from "./inventory/external/source-summary.js";

export function sampleCalc() {
  return {
    ...summarizePairs(
      "libreoffice",
      Array.from({ length: 514 }, (_, i) => ({
        kind: "fods",
        original: "outside",
        saved: "unsupported",
        noEligible: i < 33,
      })),
    ),
    assertions: aggregate(
      Array.from({ length: 514 }, (_, i) =>
        unavailable("fods", i < 33 ? 0 : i === 33 ? 414 : 23),
      ),
    ),
    flat: flatReport("26.2.7.3", 513, 1, [
      ...Array(20).fill(stopped),
      ...Array(11432).fill({
        ...stopped,
        role: "literal",
        rule: "equal",
        literal: "exact",
        shape: "scalar",
        excel: "exact",
        converted: "value",
        convertedExcel: "value",
        excelRule: "pass",
        convertedRule: "fail",
      }),
      {
        ...stopped,
        role: "predicate",
        rule: "iserror",
        shape: "scalar",
        excelRule: "pass",
        convertedRule: "pass",
        convertedExcel: "error",
      },
      { ...stopped, role: "matrix", shape: "array" },
    ]),
  } satisfies SourceReport["suites"][number];
}

export async function inspectCalc(
  page: Page,
  panel: Locator,
  synthetic: boolean,
) {
  const suite = panel.getByLabel("Test suite", { exact: true });
  await suite.selectOption("libreoffice");
  const region = panel.getByRole("region", { name: "Calc expectations" });
  await region.waitFor();
  assert.equal(
    await panel.getByLabel("Compare answers", { exact: true }).count(),
    0,
  );
  assert.doesNotMatch(await panel.innerText(), /no direct formula comparison/);
  assert.match(await region.innerText(), /11,454/);
  const source = region.getByLabel("Result from", { exact: true });
  const rules = region.getByRole("table", { name: "Original Calc rules" });
  assert.equal(await source.inputValue(), "excelRule");
  if (synthetic)
    assert.match(await rules.innerText(), /Equality\s+11,432\s+0\s+0/);
  await source.selectOption("convertedRule");
  if (synthetic)
    assert.match(await rules.innerText(), /Equality\s+0\s+11,432\s+0/);
  await region.getByText("Compare both results", { exact: true }).click();
  await region.getByText("Case details", { exact: true }).click();
  assert.match(await region.innerText(), /Matrix/);
  const initial = page.viewportSize()!;
  for (const width of [1240, 375]) {
    await page.setViewportSize({ width, height: 800 });
    assert.ok(
      await region.locator("thead th").evaluateAll((cells) =>
        cells.every((cell) => {
          const range = document.createRange();
          range.selectNodeContents(cell);
          return range.getClientRects().length === 1;
        }),
      ),
      "Keep each single-word heading together",
    );
    assert.ok(
      await region.evaluate(
        (n) =>
          n.getBoundingClientRect().right <= innerWidth + 1 &&
          n.scrollWidth <= n.clientWidth + 1 &&
          [...n.querySelectorAll("table")].every(
            (t) => t.scrollWidth <= t.parentElement!.clientWidth + 1,
          ),
      ),
      "Fit result columns without clipping counts",
    );
  }
  await page.setViewportSize(initial);
  assert.match(
    (await panel.locator("code").textContent()) ?? "",
    /sources libreoffice --assertions --calc/,
  );
  await suite.selectOption("gnumeric");
  await region.waitFor({ state: "detached" });
  assert.doesNotMatch(
    (await panel.locator("code").textContent()) ?? "",
    /--calc/,
  );
}
