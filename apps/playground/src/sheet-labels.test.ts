import { it, expect } from "vitest";
import {
  worksheetTabs,
  createWorkbook,
  createWorkbookPresenter,
  createSpreadsheet,
  sheetLabels,
} from "@dattam/core";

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

it("filters accessible sheet names while retaining IDs, full-list positions and selection", () => {
  const book = createWorkbook([
    { id: "first", name: "Team  Sales" },
    { id: "other", name: "Team Sales" },
    { id: "b", name: "Summary" },
  ]);
  const p = createWorkbookPresenter(createSpreadsheet({ workbook: book }));
  p.activate("other");
  expect(worksheetTabs(p.getSnapshot(), " AM   SAL ")).toEqual([
    { id: "first", label: "1 · Team  Sales", selected: false },
    { id: "other", label: "2 · Team Sales", selected: true },
  ]);
  expect(worksheetTabs(p.getSnapshot(), "summary")).toEqual([
    { id: "b", label: "3 · Summary", selected: false },
  ]);
  expect(worksheetTabs(p.getSnapshot(), "empty")).toEqual([]);
  p.dispose();
});

it("uses the workbook's case rules for expanded letters and word endings", () => {
  const workbook = createWorkbook([
    { id: "a", name: "Team  Sales" },
    { id: "b", name: "TEAM SALES" },
    { id: "e", name: "ΚΟΣΜΟΣ" },
    { id: "d", name: "Straße" },
  ]);
  const p = createWorkbookPresenter(createSpreadsheet({ workbook }));
  expect(worksheetTabs(p.getSnapshot(), "ΚΟΣ")[0]?.label).toBe("3 · ΚΟΣΜΟΣ");
  expect(worksheetTabs(p.getSnapshot(), "STRASSE")[0]?.label).toBe(
    "4 · Straße",
  );
  p.dispose();
});
