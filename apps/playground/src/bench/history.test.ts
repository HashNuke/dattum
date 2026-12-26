import { it, expect } from "vitest";
import { historyPaste } from "./history";
it.each([100, 1000] as const)(
  "checks all %i rows after paste, undo and redo",
  (rows) => {
    const result = historyPaste(rows);
    expect(result).toMatchObject({
      scenario: "history.paste",
      rows,
      columns: 10,
      notifications: 3,
      history: { undo: 1, redo: 0, cells: 10 * rows },
      checked: 30 * rows,
    });
    for (const value of Object.values(result.timings))
      expect(value).toBeGreaterThanOrEqual(0);
  },
);
