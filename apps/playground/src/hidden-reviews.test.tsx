// @vitest-environment jsdom
import { expect, it } from "vitest";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import {
  createWorkbook,
  createAuthoredWorkbook,
  createWorkbookPresenter,
  createWorksheetChanges,
} from "@dattum/core";
import { ChangesPane } from "./ChangesPane";
import { ConditionsPane } from "./ConditionsPane";
import { createWorkspace } from "./workspace";

it("keeps hidden content out of the changes and formatting panels while counting its impact", () => {
  const store = createWorkspace();
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      { id: "r", name: "Rates", visibility: "hidden" },
      { id: "o", name: "Orders" },
      { id: "i", name: "Internal", visibility: "veryHidden" },
    ]),
  });
  const presenter = createWorkbookPresenter(editor, { entry });
  const changes = createWorksheetChanges(editor, presenter);
  const doc = { ...store.getSnapshot().active, changes, presenter };
  const ids = ["r", "o", "i"];
  editor.apply(
    0,
    ids.map((sheetId) => ({
      sheetId,
      row: 0,
      column: 0,
      value: sheetId === "o" ? "Coffee" : "Margin",
    })),
  );
  editor.setConditions(
    1,
    ids.map((sheetId, index) => ({
      sheetId,
      row: 0,
      column: 0,
      rows: 1,
      columns: 1,
      expression: "A1>" + index,
      appearance: { fill: "#ABCDEF" },
    })),
  );
  const host = document.body.appendChild(document.createElement("div"));
  const root = createRoot(host);
  const controls = { close: () => {}, reveal: () => {} };
  try {
    flushSync(() =>
      root.render(<ChangesPane doc={doc} store={store} {...controls} />),
    );
    expect(host.querySelectorAll("option")).toHaveLength(1);
    expect(host.textContent).toContain("Orders (1)");
    expect(host.textContent).toContain("3 cells changed");
    expect(host.textContent).toContain("2 changed cells on hidden worksheets");
    expect(host.innerHTML).not.toMatch(/Rates|Internal|Margin/);
    flushSync(() =>
      root.render(<ConditionsPane presenter={presenter} {...controls} />),
    );
    expect(host.textContent).toContain("Workbook rules · 3 of 32");
    expect(host.textContent).toContain("2 rules on hidden worksheets");
    expect(host.textContent).toContain("2. Orders");
    expect(host.querySelectorAll(".condition-item")).toHaveLength(1);
    expect(host.innerHTML).not.toMatch(/Rates|Internal/);
  } finally {
    flushSync(() => root.unmount());
    changes.dispose();
    presenter.dispose();
    store.dispose();
    host.remove();
  }
});
