import * as core from "@dattam/core";
import { vi } from "vitest";
import { expect, it } from "vitest";
import { sheetWorkload } from "./worksheet-sheets";

it("compares navigation on a populated sheet before and after a structural undo and redo", async () => {
  const data = await sheetWorkload(300);
  expect(data).toMatchObject({
    scenario: "worksheet.sheets",
    rows: 300,
    revision: 3,
    switches: 100,
    steps: 1,
    added: "Sheet 1",
    selected: "A300",
    formulaResults: ["#REF!", 1, "#REF!", 1],
    sheets: 3,
  });
  for (const ms of [
    data.setupMs,
    data.beforeMs,
    data.addMs,
    data.undoMs,
    data.redoMs,
    data.afterMs,
  ])
    expect(ms).toBeGreaterThanOrEqual(0);
});

it("rejects a skipped round trip even if the last selection looks correct", async () => {
  const create = core.createWorkbookPresenter;
  const spy = vi
    .spyOn(core, "createWorkbookPresenter")
    .mockImplementationOnce((...args) => {
      const p = create(...args);
      vi.spyOn(p, "activate")
        .mockImplementationOnce(() => {})
        .mockImplementationOnce(() => {});
      return p;
    });
  try {
    await expect(sheetWorkload(300)).rejects.toThrow(
      "Expected alternating worksheets",
    );
  } finally {
    spy.mockRestore();
  }
});
