import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  numberTools,
  appearanceAt,
  numberFormatAt,
  readStoredCell,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" },
  b = { ...a, column: 1 };
const range = { ...a, rows: 1, columns: 1 };
function setup() {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([
      { id: "s", name: "Sales", cells: [{ ...a, value: 0.125 }] },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const { group, commands } = numberTools();
  const menu = createWorksheetMenus(p, {}, { ribbon: [group], commands });
  const format = () => menu.items("ribbon")[0];
  const pick = (key: string) =>
    menu.run("numberFormat", "ribbon", { key, snapshot: p.getSnapshot() });
  return { editor, p, menu, pick, format };
}
it("formats a range once and restores crossed codes on undo, independent of style", async () => {
  const { editor, p, menu, pick, format } = setup();
  editor.applyFormats(0, [
    { ...range, appearance: { bold: true } },
    { ...range, ...b, code: "0.00" },
  ]);
  expect(format().current).toBe("General");
  await menu.run("percent", "ribbon");
  expect(format().current).toBe("0.0%");
  expect(readStoredCell(editor.getWorkbook().sheets[0], a)).toBe(0.125);
  expect(p.getSnapshot().draft).toBe("0.125");
  expect(p.project(1, 2).rows[0].cells[0].text).toBe("12.5%");
  p.extend(b);
  expect(format().current).toBe("mixed");
  await menu.run("currency", "ribbon");
  expect(format().current).toBe('"$"#,##0.00');
  p.undo();
  expect(format().current).toBe("mixed");
  expect(numberFormatAt(editor.getWorkbook(), b)).toBe("0.00");
  await pick("General");
  expect(format().current).toBe("General");
  expect(appearanceAt(editor.getWorkbook(), a)).toEqual({ bold: true });
  await menu.run("groupDigits", "ribbon");
  expect(format().current).toBe("#,##0.00");
  for (const code of ["yyyy-mm-dd", "hh:mm:ss", "0.00%"]) {
    await pick(code);
    expect(format().current).toBe(code);
  }
  await expect(pick("invalid")).rejects.toThrow();
  menu.dispose();
  p.dispose();
});
it("works in constant cell count on tall ranges and protects hidden number codes", async () => {
  const { editor, p, menu, pick, format } = setup();
  p.extend({ ...b, row: 99999 });
  await pick("0.0%");
  expect(editor.getWorkbook().formats).toHaveLength(1);
  p.select(a);
  editor.applyFormats(1, [{ ...range, ...b, code: "General" }]);
  p.extend(b);
  expect(format().current).toBe("mixed");
  p.select(a);
  editor.applyLayout(2, [{ ...range, kind: "merge", columns: 2 }]);
  expect(format().disabled).toBe(true);
  await expect(pick("0%")).rejects.toThrow();
  expect(numberFormatAt(editor.getWorkbook(), b)).toBe("General");
  menu.dispose();
  p.dispose();
});
