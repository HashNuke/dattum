// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  formulaTools,
} from "@dattum/core";
import { mountWorksheet } from "@dattum/dom";
import { WorksheetGrid } from "@dattum/react";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";

it.each(["plain", "react"])(
  "uses shared Lucide formula controls in %s",
  async (kind) => {
    const host = document.body.appendChild(document.createElement("div"));
    const { editor, entry } = createAuthoredWorkbook({
      source: "new",
      formulas: true,
      workbook: createWorkbook([
        {
          id: "s",
          name: "Sales",
          cells: [
            { row: 0, column: 0, value: 2 },
            { row: 1, column: 0, value: 3 },
          ],
        },
      ]),
    });
    const presenter = createWorkbookPresenter(editor, { entry });
    const { group, commands } = formulaTools();
    const props = {
      presenter,
      rows: 4,
      columns: 2,
      menus: { ribbon: [group], commands },
    };
    const mount = () => {
      if (kind === "plain") return mountWorksheet(host, props);
      const root = createRoot(host);
      flushSync(() => root.render(<WorksheetGrid {...props} />));
      return () => flushSync(() => root.unmount());
    };
    const cleanup = mount();
    const click = async (id: string) => {
      const button = host.querySelector<HTMLButtonElement>(
        '[data-command="' + id + '"]',
      )!;
      expect(button.querySelector("svg.lucide")).toBeTruthy();
      button.click();
      await new Promise((resolve) => setTimeout(resolve, 0));
    };
    const cell = () => host.querySelector('td[data-column="0"][data-row="2"]')!;
    try {
      presenter.select({ row: 2, column: 0 });
      await click("autoSum");
      await vi.waitFor(() => expect(cell().textContent).toBe("5"));
      await click("showFormulas");
      expect(cell().textContent).toBe("=SUM(A1:A2)");
      expect(editor.history().undo).toBe(1);
    } finally {
      cleanup();
      presenter.dispose();
      host.remove();
    }
  },
);
