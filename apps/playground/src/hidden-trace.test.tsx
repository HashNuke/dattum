// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import {
  createWorkbook,
  createAuthoredWorkbook,
  createWorkbookPresenter,
} from "@dattum/core";
import { TracePane } from "./TracePane";

it("keeps an all-hidden page navigable, counts matches, and renders no hidden labels or replacement actions", () => {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "r",
        name: "Rates",
        visibility: "veryHidden",
        cells: Array.from({ length: 51 }, (_, row) => ({
          row,
          column: 0,
          value: { formula: "Orders!A1" },
        })),
      },
      {
        id: "o",
        name: "Orders",
        cells: [
          { row: 0, column: 0, value: 5 },
          { row: 0, column: 1, value: { formula: "A1*2" } },
        ],
      },
      {
        id: "c",
        name: "Catalog",
        cells: [{ row: 0, column: 0, value: { formula: "Rates!A1" } }],
      },
    ]),
  });
  const presenter = createWorkbookPresenter(editor, { entry });
  const host = document.body.appendChild(document.createElement("div"));
  const root = createRoot(host);
  const next = () =>
    [...host.querySelectorAll("button")].find(
      (b) => b.textContent === "Next matches",
    )!;
  try {
    flushSync(() =>
      root.render(
        <TracePane
          presenter={presenter}
          initial="dependents"
          close={() => {}}
          reveal={() => {}}
        />,
      ),
    );
    expect(host.textContent).toContain(
      "At least 25 matches on hidden worksheets",
    );
    expect(host.textContent).not.toContain("No matching formulas");
    expect(host.innerHTML).not.toMatch(/Rates|Replace /);
    flushSync(() => next().click());
    expect(host.textContent).toContain(
      "At least 50 matches on hidden worksheets",
    );
    expect(document.activeElement).toBe(next());
    const focus = vi.spyOn(HTMLElement.prototype, "focus");
    try {
      flushSync(() => next().click());
      expect(document.activeElement?.textContent).toBe("Orders!B1");
      // The hidden count can push this button below a phone's pane.
      expect(focus.mock.lastCall?.[0]?.preventScroll).not.toBe(true);
    } finally {
      focus.mockRestore();
    }
    expect(host.textContent).toContain("51 matches on hidden worksheets");
    expect(host.textContent).not.toContain("At least");
    expect(host.textContent).toContain("Orders!B1");
    expect(host.innerHTML).not.toMatch(/Rates|Replace /);
    expect(next()).toBeUndefined();
    flushSync(() =>
      host.querySelector<HTMLInputElement>("input[type=checkbox]")!.click(),
    );
    flushSync(() => next().click());
    flushSync(() => next().click());
    expect(host.textContent).toContain("Catalog!A1");
    expect(host.textContent).toContain("via Hidden worksheet");
    expect(host.innerHTML).not.toMatch(/Rates|Replace /);
    flushSync(() =>
      [...host.querySelectorAll("button")]
        .find((b) => b.textContent === "Catalog!A1")!
        .click(),
    );
    expect(presenter.getSnapshot().sheetId).toBe("c");
  } finally {
    flushSync(() => root.unmount());
    presenter.dispose();
    host.remove();
  }
});
it("makes the first 25 results editable after checking the whole visible query", () => {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "o",
        name: "Orders",
        cells: Array.from({ length: 26 }, (_, row) => ({
          row,
          column: 1,
          value: { formula: row < 25 ? "A1*2" : "SUM(A1:A2)" },
        })),
      },
      { id: "x", name: "Other", visibility: "hidden" },
    ]),
  });
  const presenter = createWorkbookPresenter(editor, { entry });
  const host = document.body.appendChild(document.createElement("div"));
  const root = createRoot(host);
  const click = (label: string) =>
    flushSync(() =>
      [...host.querySelectorAll("button")]
        .find((b) => b.textContent === label)!
        .click(),
    );
  const choices = () => host.querySelectorAll('input[aria-label^="Replace "]');
  try {
    flushSync(() =>
      root.render(
        <TracePane
          presenter={presenter}
          initial="dependents"
          close={() => {}}
          reveal={() => {}}
        />,
      ),
    );
    expect(choices()).toHaveLength(0);
    expect(host.textContent).toContain("Check the remaining matches");
    click("Next matches");
    expect(choices()).toHaveLength(0);
    click("First matches");
    expect(choices()).toHaveLength(25);
    expect(host.textContent).not.toContain("Check the remaining matches");
  } finally {
    flushSync(() => root.unmount());
    presenter.dispose();
    host.remove();
  }
});
