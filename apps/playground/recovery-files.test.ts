import { expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { recoveryFiles } from "./recovery-files.js";

it("keeps the original and makes three independent, reproducible interrupted-save examples", () => {
  const { original, truncated, missing, incomplete } = recoveryFiles();
  const control = readFileSync(
    new URL("../../packages/xlsx/fixtures/edited-output.xlsx", import.meta.url),
  );
  expect(recoveryFiles()).toEqual({ original, truncated, missing, incomplete });
  expect(original).toEqual(control);
  expect(truncated.length).toBeLessThan(control.length);
  expect(truncated).toEqual(control.subarray(0, truncated.length));
  const parts = unzipSync(control);
  const target = "xl/worksheets/sheet1.xml";
  const xml = strFromU8(parts[target]);
  expect(xml.endsWith("</worksheet>")).toBe(true);
  delete parts[target];
  expect(unzipSync(missing)).toEqual(parts);
  const partial = unzipSync(incomplete);
  expect(strFromU8(partial[target]) + "</worksheet>").toBe(xml);
  delete partial[target];
  expect(partial).toEqual(parts);
});
