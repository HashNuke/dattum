import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  fontTools,
  appearanceAt,
  numberFormatAt,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" },
  b = { ...a, column: 1 };
const range = { ...a, rows: 1, columns: 1 };
function setup() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
  });
  const p = createWorkbookPresenter(editor);
  const model = createWorksheetMenus(p, {}, fontTools());
  const item = (id: string) =>
    model.items("ribbon", 1).find((i) => i.id === id)!;
  const pick = (id: string, key: string) =>
    model.run(id, "ribbon", { key, snapshot: p.getSnapshot() });
  return { editor, p, model, item, pick };
}
it("formats one attribute through a mixed selection and only resets the requested attribute", async () => {
  const { editor, p, model, item, pick } = setup();
  editor.applyFormats(0, [
    { ...range, code: "0.00" },
    { ...range, appearance: { bold: true, fontSize: 18, fill: "#FAFAFA" } },
  ]);
  p.extend(b);
  expect(item("fontSize").current).toBe("mixed");
  expect(item("fontFamily").current).toBeUndefined();
  await pick("fontSize", "14");
  expect(item("fontSize").current).toBe("14");
  p.undo();
  expect(item("fontSize").current).toBe("mixed");
  expect(appearanceAt(editor.getWorkbook(), b)).toBeUndefined();
  p.redo();
  await pick("fontFamily", "Georgia");
  await pick("textColor", "#25549F");
  await pick("fillColor", "#FFF2A8");
  await pick("fontSize", "reset");
  expect(appearanceAt(editor.getWorkbook(), a)).toEqual({
    bold: true,
    fontFamily: "Georgia",
    color: "#25549F",
    fill: "#FFF2A8",
  });
  expect(appearanceAt(editor.getWorkbook(), b)).toEqual({
    fontFamily: "Georgia",
    color: "#25549F",
    fill: "#FFF2A8",
  });
  expect(numberFormatAt(editor.getWorkbook(), a)).toBe("0.00");
  await model.run("fill", "ribbon");
  expect(appearanceAt(editor.getWorkbook(), b)?.fill).toBeUndefined();
  await pick("textColor", "reset");
  await pick("fontFamily", "reset");
  expect(appearanceAt(editor.getWorkbook(), b)).toBeUndefined();
  model.dispose();
  p.dispose();
});
it("protects hidden styles and remains a bounded operation on tall selections", async () => {
  const { editor, p, model, item, pick } = setup();
  p.extend({ ...b, row: 99999 });
  await pick("fontFamily", "Arial");
  expect(editor.getWorkbook().formats).toHaveLength(1);
  p.select(a);
  editor.applyFormats(1, [{ ...range, ...b, appearance: { bold: true } }]);
  editor.applyLayout(2, [{ ...range, columns: 2, kind: "merge" }]);
  expect(item("fontSize").disabled).toBe(true);
  await expect(pick("fontSize", "12")).rejects.toThrow();
  expect(appearanceAt(editor.getWorkbook(), b)).toEqual({ bold: true });
  model.dispose();
  p.dispose();
});
it("distinguishes uniform custom colors and compares RGB case-insensitively", async () => {
  const { editor, p, model, item } = setup();
  editor.applyFormats(
    0,
    ["#fff2a8", "#FFF2A8"].map((fill, column) => ({
      ...range,
      column,
      appearance: { fill, color: "#123456", border: "#536173" },
    })),
  );
  expect(item("textColor").current).toBe("custom");
  expect(item("fill").pressed).toBe(true);
  p.extend(b);
  expect(item("fillColor").current).toBe("#FFF2A8");
  expect(item("textColor").current).toBe("custom");
  expect(item("fill").pressed).toBe(true);
  await model.run("fill", "ribbon");
  expect(appearanceAt(editor.getWorkbook(), a)).toEqual({
    color: "#123456",
    border: "#536173",
  });
  model.dispose();
  p.dispose();
});
