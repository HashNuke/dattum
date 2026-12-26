import { it, expect, vi } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createCalculation,
  copySelection,
  registerCopyPolicy,
} from "./src/index.js";

function fixture() {
  return createSpreadsheet({
    workbook: createWorkbook(
      [
        {
          id: "s",
          name: "Sales",
          cells: [
            { row: 0, column: 0, value: 2 },
            { row: 0, column: 1, value: { formula: "A1*4.5", cached: 0 } },
            { row: 0, column: 2, value: { formula: "B1+1" } },
            { row: 0, column: 3, value: { formula: "1/0" } },
          ],
        },
      ],
      1900,
      [
        {
          sheetId: "s",
          row: 0,
          column: 1,
          rows: 1,
          columns: 1,
          code: '"$"#,##0.00',
        },
      ],
    ),
  });
}
const amount = { row: 0, column: 1 };
it("renders and copies live results only for an explicitly calculating presenter", () => {
  const editor = fixture();
  const live = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  const imported = createWorkbookPresenter(editor);
  live.select(amount);
  imported.select(amount);
  expect(live.getSnapshot()).toMatchObject({
    draft: "=A1*4.5",
    readOnly: true,
    cacheStatus: undefined,
  });
  expect(imported.getSnapshot()).toMatchObject({
    draft: "",
    readOnly: true,
    cacheStatus: "unverified",
  });
  expect(live.project(1, 4).rows[0].cells.map((c) => c.text)).toEqual([
    "2",
    "$9.00",
    "10",
    "#DIV/0!",
  ]);
  expect(copySelection(live).text).toBe("$9.00");
  expect(copySelection(imported).text).toBe("$0.00");
  expect(() => copySelection(live, { formulas: true })).toThrow(/permitted/);
  const allow = registerCopyPolicy(live, () => true);
  expect(copySelection(live, { formulas: true, safe: false }).text).toBe(
    "=A1*4.5",
  );
  allow();
  editor.apply(0, [{ sheetId: "s", row: 0, column: 0, value: 4 }]);
  expect(
    JSON.parse(
      copySelection(live, { format: "json", representation: "raw" }).text,
    ).rows,
  ).toEqual([[{ type: "number", value: 18 }]]);
  expect(copySelection(imported).text).toBe("Stale");
  expect(live.project(1, 4).rows[0].cells[2].text).toBe("19");
  live.undo();
  expect(copySelection(live).text).toBe("$9.00");
  live.redo();
  expect(copySelection(live).text).toBe("$18.00");
  live.dispose();
  imported.dispose();
});
it("routes live scalars through custom display formatters and releases calculation with the presenter", () => {
  const editor = fixture();
  const engine = createCalculation(editor);
  const dispose = vi.spyOn(engine, "dispose");
  const live = createWorkbookPresenter(editor, { calculate: () => engine });
  live.select(amount);
  live.formatters.register(
    { ...amount, sheetId: "s" },
    ({ value }) => "Amount " + value,
  );
  expect(live.project(1, 4).rows[0].cells[1].text).toBe("Amount 9");
  expect(copySelection(live).text).toBe("Amount 9");
  live.dispose();
  live.dispose();
  expect(dispose).toHaveBeenCalledOnce();
});
it("refuses a stale result read after another edit or presenter disposal", () => {
  const editor = fixture();
  const live = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  const old = live.getSnapshot().calculated!;
  editor.apply(0, [{ sheetId: "s", row: 0, column: 0, value: 7 }]);
  expect(() => old({ ...amount, sheetId: "s" })).toThrow(/Stale/);
  const next = live.getSnapshot().calculated!;
  expect(next({ ...amount, sheetId: "s" })).toBe(31.5);
  live.dispose();
  expect(() => next({ ...amount, sheetId: "s" })).toThrow(/disposed/);
});
it("cannot read the next revision from a reentrant target getter", () => {
  const editor = fixture();
  const live = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  const read = live.getSnapshot().calculated!;
  let once = true;
  expect(() =>
    read({
      ...amount,
      get sheetId() {
        if (once) {
          once = false;
          editor.apply(0, [{ sheetId: "s", row: 0, column: 0, value: 7 }]);
        }
        return "s";
      },
    }),
  ).toThrow(/Stale/);
  live.dispose();
});
it("checks for disposal even when the host shares the lifetime of a custom reader", () => {
  const editor = fixture();
  const shared = createCalculation(editor);
  const live = createWorkbookPresenter(editor, {
    calculate: () => ({ ...shared, dispose: () => {} }),
  });
  const read = live.getSnapshot().calculated!;
  live.dispose();
  expect(() => read({ ...amount, sheetId: "s" })).toThrow(/disposed/);
  shared.dispose();
});
