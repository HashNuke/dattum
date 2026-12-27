import { it, expect } from "vitest";
import { sheetLabels } from "./sheet-labels";

it("keeps literal names and uses matching sheet positions when speech labels collide", () => {
  const sheets = [
    { id: "A", name: "Tea's  shelf" },
    { id: "C", name: "Tea's shelf" },
    { id: "B", name: "Sales" },
  ];
  const label = sheetLabels(sheets);
  expect(label(sheets[0])).toBe("1 · Tea's  shelf");
  expect(label(sheets[1])).toBe("2 · Tea's shelf");
  expect(label(sheets[0], "D1:F4")).toBe("1 · 'Tea''s  shelf'!D1:F4");
  expect(label(sheets[2], "B4:F5")).toBe("3 · Sales!B4:F5");
  expect(sheetLabels(sheets.slice(1))(sheets[2])).toBe("Sales");
});
