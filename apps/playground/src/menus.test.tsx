// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { mountWorksheet } from "@dattam/dom";
import { WorksheetGrid } from "@dattam/react";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattam/core";
it.each(["dom", "react"])(
  "shares context targets, keyboard behavior and custom layouts in %s",
  async (mode) => {
    const host = document.body.appendChild(document.createElement("div"));
    const presenter = createWorkbookPresenter(
      createSpreadsheet({
        workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
      }),
    );
    const run = vi.fn();
    const props = {
      presenter,
      rows: 4,
      columns: 4,
      menus: {
        bar: [{ label: "Tools", items: ["host:inspect"] }],
        context: ["host:inspect"],
        commands: [{ id: "host:inspect", label: "Inspect", run }],
      },
    };
    const root = mode === "react" ? createRoot(host) : undefined;
    const off = root ? () => root.unmount() : mountWorksheet(host, props);
    if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
    const td = (i: number) => host.querySelectorAll("td")[i];
    const key = (key: string, shiftKey = false) =>
      document.activeElement!.dispatchEvent(
        new KeyboardEvent("keydown", {
          key,
          shiftKey,
          bubbles: true,
          cancelable: true,
        }),
      );
    const menu = () => document.querySelector<HTMLElement>('[role="menu"]');
    const context = (i: number) =>
      td(i).dispatchEvent(
        new MouseEvent("contextmenu", {
          bubbles: true,
          cancelable: true,
          button: 2,
        }),
      );
    try {
      expect(host.querySelector('[role="menubar"]')?.textContent).toBe("Tools");
      td(0).click();
      key("F10");
      expect(document.activeElement?.textContent).toBe("Tools");
      key("ArrowDown");
      expect(menu()?.textContent).toBe("Inspect");
      menu()!.querySelector("button")!.click();
      await Promise.resolve();
      expect(run).toHaveBeenCalledWith(
        expect.objectContaining({ origin: "bar" }),
      );
      presenter.extend({ row: 1, column: 1 });
      expect(context(1)).toBe(false);
      expect(presenter.getSnapshot().range.rows).toBe(2);
      key("Escape");
      expect(document.activeElement).toBe(td(5));
      context(7);
      expect(presenter.getSnapshot().selection).toEqual({ row: 1, column: 3 });
      menu()!.querySelector("button")!.click();
      await Promise.resolve();
      expect(run).toHaveBeenCalledWith(
        expect.objectContaining({ origin: "context" }),
      );
      td(7).focus();
      key("F10", true);
      expect(menu()).toBeTruthy();
      presenter.move(1, 0, false);
      expect(menu()).toBeNull();
      presenter.draft("pending");
      expect(context(0)).toBe(true);
      presenter.cancel();
      context(0);
    } finally {
      off();
      presenter.dispose();
      host.remove();
    }
    expect(menu()).toBeNull();
  },
);
it("preserves native text actions and focuses the destination of Go to", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const presenter = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  const off = mountWorksheet(host, {
    presenter,
    rows: 4,
    columns: 4,
    menus: true,
  });
  try {
    const cells = host.querySelectorAll("td");
    cells[6].click();
    const input = cells[6].appendChild(document.createElement("input"));
    expect(
      input.dispatchEvent(
        new MouseEvent("contextmenu", { bubbles: true, cancelable: true }),
      ),
    ).toBe(true);
    host
      .querySelectorAll<HTMLButtonElement>('[role="menubar"] button')[1]
      .click();
    document.querySelector<HTMLButtonElement>('[role="menu"] button')!.click();
    expect(document.activeElement).toBe(cells[0]);
  } finally {
    off();
    presenter.dispose();
    host.remove();
  }
});
it("keeps the active grid and draft when React supplies a fresh layout", () => {
  const host = document.body.appendChild(document.createElement("div")),
    root = createRoot(host);
  const presenter = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  function render() {
    flushSync(() =>
      root.render(
        <WorksheetGrid
          presenter={presenter}
          rows={3}
          columns={3}
          menus={{ context: ["copy"] }}
        />,
      ),
    );
  }
  try {
    render();
    const cell = host.querySelector("td")!;
    cell.dispatchEvent(
      new MouseEvent("contextmenu", { bubbles: true, cancelable: true }),
    );
    render();
    expect(document.querySelector('[role="menu"]')).toBeTruthy();
    presenter.move(1, 0, false);
    cell.focus();
    render();
    expect(document.activeElement).toBe(cell);
    const field = host.querySelector("textarea")!;
    field.focus();
    presenter.draft("abc");
    render();
    expect(document.activeElement).toBe(field);
    expect(field.value).toBe("abc");
  } finally {
    root.unmount();
    host.remove();
    presenter.dispose();
  }
});
