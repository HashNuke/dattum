import { expect, it, vi } from "vitest";
import {
  createFormulaReader,
  createFormulaSheet,
  type FormulaChange,
} from "@dattum/formulas";

it("keeps a value-only table reader current without a dependency inspector", () => {
  const snapshot = (revision: number) => ({
    revision,
    sheets: [
      createFormulaSheet({
        id: "s",
        name: "Sales",
        cells: [
          { row: 0, column: 0, value: revision + 2 },
          { row: 0, column: 1, value: { formula: "A1*4", cached: 0 } },
        ],
      }),
    ],
  });
  let current = snapshot(0),
    commit!: (change: FormulaChange) => void;
  const stop = vi.fn();
  const values = createFormulaReader({
    getSnapshot: () => current,
    subscribe(listener) {
      commit = listener;
      return stop;
    },
  });
  const result = { sheetId: "s", row: 0, column: 1 };
  expect(values).not.toHaveProperty("dependencies");
  expect(values.read(result)).toBe(8);
  current = snapshot(1);
  commit({ revision: 1, changes: [{ ...result, column: 0 }] });
  expect(values.read(result)).toBe(12);
  values.dispose();
  expect(stop).toHaveBeenCalledOnce();
  expect(() => values.read(result)).toThrow(/disposed/i);
});
