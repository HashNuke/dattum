import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  appearanceAt,
  numberFormatAt,
} from "./src/index.js";
function setup() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
  });
  const p = createWorkbookPresenter(editor),
    m = createWorksheetMenus(p, {}, { ribbon: true });
  const bold = () =>
    m.ribbon
      .flatMap((_, i) => m.items("ribbon", i))
      .find((item) => item.id === "bold")!;
  return { editor, p, m, bold };
}
it("toggles mixed selection styles atomically without flattening fills or number codes", async () => {
  const { editor, p, m, bold } = setup();
  const at = { sheetId: "s", row: 0, column: 0 },
    range = { ...at, rows: 1, columns: 1 };
  editor.applyFormats(0, [
    { ...range, appearance: { fill: "#ABCD00", bold: true } },
    { ...range, code: "0.00" },
  ]);
  p.extend({ row: 0, column: 1 });
  expect(bold().pressed).toBe("mixed");
  expect(m.context).not.toContain("bold");
  await m.run("bold", "ribbon");
  expect(bold().pressed).toBe(true);
  expect(appearanceAt(editor.getWorkbook(), at)).toEqual({
    fill: "#ABCD00",
    bold: true,
  });
  await m.run("bold", "ribbon");
  expect(appearanceAt(editor.getWorkbook(), at)).toEqual({ fill: "#ABCD00" });
  expect(numberFormatAt(editor.getWorkbook(), at)).toBe("0.00");
  p.undo();
  expect(bold().pressed).toBe(true);
  p.undo();
  expect(bold().pressed).toBe("mixed");
  p.draft("pending");
  expect(bold().disabled).toBe(true);
  await expect(m.run("bold", "ribbon")).rejects.toThrow();
  m.dispose();
  p.dispose();
});
it("formats a tall range as one rectangle and accepts custom groups", async () => {
  const { editor, p, m } = setup();
  p.extend({ row: 99999, column: 0 });
  await m.run("italic", "ribbon");
  await m.run("underline", "ribbon");
  expect(editor.getWorkbook().formats).toMatchObject([
    { rows: 100000, appearance: { italic: true, underline: true } },
  ]);
  const small = createWorksheetMenus(
    p,
    {},
    { ribbon: [{ label: "Text", items: ["bold"] }] },
  );
  await expect(small.run("italic", "ribbon")).rejects.toThrow();
  small.dispose();
  m.dispose();
  p.dispose();
});
it("keeps merges intact when another row has a vertical style boundary", async () => {
  const { editor, p, m } = setup();
  const a = { sheetId: "s", row: 0, column: 0 },
    below = { ...a, row: 1 };
  editor.applyLayout(0, [{ ...a, kind: "merge", columns: 2, rows: 1 }]);
  editor.applyFormats(1, [
    { ...below, rows: 1, columns: 1, appearance: { fill: "#ABCDEF" } },
  ]);
  p.extend({ row: 1, column: 1 });
  await m.run("bold", "ribbon");
  expect(appearanceAt(editor.getWorkbook(), below)).toEqual({
    bold: true,
    fill: "#ABCDEF",
  });
  p.undo();
  expect(appearanceAt(editor.getWorkbook(), below)).toEqual({
    fill: "#ABCDEF",
  });
  m.dispose();
  p.dispose();
});
it("captures a selection patch before checking its bounds", () => {
  const { editor, p, m } = setup();
  let n = 0;
  const patch = {
    sheetId: "s",
    row: 0,
    columns: 1,
    rows: 1,
    get column() {
      return n++ < 2 ? 0 : 1;
    },
    appearance: { bold: true },
  };
  p.formatSelection(p.getSnapshot(), [patch]);
  expect(n).toBe(1);
  expect(
    appearanceAt(editor.getWorkbook(), { sheetId: "s", row: 0, column: 1 }),
  ).toBeUndefined();
  expect(() =>
    p.formatSelection(p.getSnapshot(), [
      {
        ...patch,
        get column() {
          p.move(1, 0, false);
          return 0;
        },
      },
    ]),
  ).toThrow();
  m.dispose();
  p.dispose();
});
it("preserves hidden formatting under a merge by disabling destructive toggles", async () => {
  const { editor, p, m, bold } = setup();
  const b = { sheetId: "s", column: 1, row: 0 };
  editor.applyFormats(0, [
    { ...b, rows: 1, columns: 1, appearance: { fill: "#ABCDEF" } },
  ]);
  editor.applyLayout(1, [
    { kind: "merge", sheetId: "s", row: 0, column: 0, rows: 1, columns: 2 },
  ]);
  expect(bold().disabled).toBe(true);
  await expect(m.run("bold", "ribbon")).rejects.toThrow();
  expect(appearanceAt(editor.getWorkbook(), b)?.fill).toBe("#ABCDEF");
  m.dispose();
  p.dispose();
});
