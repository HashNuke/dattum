import { it, expect } from "vitest";
import { inventory, installRestock, stockRule, RESTOCK } from "./inventory";
import { readStoredCell } from "@dattum/core";
it("installs the same validation and restock action without a view", () => {
  const editor = inventory();
  const stop = editor.registerValidator(stockRule);
  const target = { sheetId: "inventory", row: 1, column: 1 };
  const value = () => readStoredCell(editor.getWorkbook().sheets[0], target);
  expect(() => editor.apply(0, [{ ...target, value: -1 }])).toThrow(
    /nonnegative/,
  );
  expect(() => editor.apply(0, [{ ...target, value: undefined }])).toThrow(
    /nonnegative/,
  );
  for (let i = 0; i < 3; i++) {
    const remove = installRestock(editor);
    expect(editor.dispatchCommand(RESTOCK, { sheetId: "other", row: 1 })).toBe(
      false,
    );
    expect(editor.dispatchCommand(RESTOCK, target)).toBe(true);
    expect(value()).toBe(34 + 10 * i);
    remove();
    expect(editor.dispatchCommand(RESTOCK, target)).toBe(false);
  }
  stop();
  editor.apply(3, [{ ...target, value: -1 }]);
  expect(value()).toBe(-1);
});
