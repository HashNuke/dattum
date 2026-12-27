// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { bindWorksheetMenus, mountWorksheet } from "@dattum/dom";
import { WorksheetGrid, WorkbookSheet } from "@dattum/react";
import {
  createSpreadsheet,
  fontTools,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattum/core";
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
  function render(context = ["copy"]) {
    flushSync(() =>
      root.render(
        <WorksheetGrid
          presenter={presenter}
          rows={3}
          columns={3}
          menus={{ context }}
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
    field.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    host
      .querySelector('td[tabindex="0"]')!
      .dispatchEvent(
        new KeyboardEvent("keydown", { key: "F2", bubbles: true }),
      );
    expect(host.querySelector("td textarea")).toBeTruthy();
    presenter.draft("abc");
    field.focus();
    field.setSelectionRange(1, 1);
    render(["copy", "paste"]);
    field.dispatchEvent(
      new KeyboardEvent("keydown", { key: "F10", bubbles: true }),
    );
    expect(document.activeElement?.textContent).toBe("Edit");
    document.activeElement!.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    expect(document.activeElement).toBe(field);
    expect(field.selectionStart).toBe(1);
  } finally {
    root.unmount();
    host.remove();
    presenter.dispose();
  }
});
it.each(["dom", "react"])(
  "renders custom Home groups and returns focus to the worksheet in %s",
  async (mode) => {
    const host = document.body.appendChild(document.createElement("div")),
      presenter = createWorkbookPresenter(
        createSpreadsheet({
          workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
        }),
      );
    const props = {
      presenter,
      rows: 2,
      columns: 2,
      menus: {
        ribbon: [{ label: "Font", items: ["bold", "italic", "first"] }],
      },
    };
    const root = mode === "react" ? createRoot(host) : undefined;
    const off = root ? () => root.unmount() : mountWorksheet(host, props);
    if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
    try {
      const buttons = host.querySelectorAll<HTMLButtonElement>(
        '[role="toolbar"] button',
      );
      expect(buttons).toHaveLength(3);
      const cell = host.querySelector("td")!;
      cell.focus();
      buttons[0].click();
      await vi.waitFor(() =>
        expect(buttons[0].getAttribute("aria-pressed")).toBe("true"),
      );
      expect(document.activeElement).toBe(cell);
      expect(buttons[0].getAttribute("aria-pressed")).toBe("true");
      expect(cell.style.fontWeight).toBe("700");
      buttons[0].focus();
      buttons[0].dispatchEvent(
        new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }),
      );
      expect(document.activeElement).toBe(buttons[1]);
      presenter.undo();
      expect(buttons[0].getAttribute("aria-pressed")).toBe("false");
      presenter.move(1, 1, false);
      buttons[2].click();
      await vi.waitFor(() => expect(document.activeElement).toBe(cell));
    } finally {
      off();
      presenter.dispose();
      host.remove();
    }
  },
);
it("refreshes host command state without replacing the ribbon", () => {
  const host = document.body.appendChild(document.createElement("div")),
    root = createRoot(host);
  const presenter = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  const run = vi.fn();
  function render(active: boolean) {
    flushSync(() =>
      root.render(
        <WorksheetGrid
          presenter={presenter}
          rows={2}
          columns={2}
          menus={{
            ribbon: [{ label: "Custom", items: ["host"] }],
            commands: [
              {
                id: "host",
                label: "Host",
                pressed: () => active,
                enabled: () => active,
                run,
              },
            ],
          }}
        />,
      ),
    );
  }
  try {
    render(false);
    const b = host.querySelector<HTMLButtonElement>('[role="toolbar"] button')!;
    expect(b.getAttribute("aria-disabled")).toBe("true");
    render(true);
    expect(b.getAttribute("aria-disabled")).toBe("false");
    expect(b.getAttribute("aria-pressed")).toBe("true");
    b.click();
    expect(run).toHaveBeenCalledOnce();
  } finally {
    root.unmount();
    host.remove();
    presenter.dispose();
  }
});
it.each(["dom", "react"])(
  "keeps a ribbon choice scoped to the current worksheet and binding in %s",
  async (mode) => {
    const host = document.body.appendChild(document.createElement("div"));
    const root = mode === "react" ? createRoot(host) : undefined;
    const presenter = createWorkbookPresenter(
      createSpreadsheet({
        workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
      }),
    );
    const first = vi.fn(),
      latest = vi.fn();
    const buttons = () =>
      Array.from(
        document.querySelectorAll<HTMLButtonElement>('[role="menuitemradio"]'),
      );
    const trigger = () =>
      host.querySelector<HTMLButtonElement>('[data-command="paper"]')!;
    const key = (value: string) =>
      document.activeElement?.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: value,
          bubbles: true,
          cancelable: true,
        }),
      );
    let off = () => {};
    function render(
      choose = first,
      label = "A4",
      current = "a4",
      enabled = true,
    ) {
      const props = {
        presenter,
        rows: 2,
        columns: 2,
        menus: {
          ribbon: [{ label: "Layout", items: ["paper", "bold"] }],
          commands: [
            {
              id: "paper",
              label: "Paper",
              choices: [
                { key: "a4", label },
                { key: "letter", label: "Letter", swatch: "#FFFFEE" },
              ],
              current: () => current,
              enabled: () => enabled,
              choose,
            },
          ],
        },
      };
      if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
      else off = mountWorksheet(host, props);
    }
    try {
      render();
      trigger().focus();
      key("ArrowDown");
      expect(buttons()).toHaveLength(2);
      expect(document.activeElement).toBe(buttons()[0]);
      expect(buttons()[0].getAttribute("aria-checked")).toBe("true");
      expect(trigger().getAttribute("aria-expanded")).toBe("true");
      key("ArrowDown");
      expect(document.activeElement).toBe(buttons()[1]);
      key("Escape");
      expect(document.activeElement).toBe(trigger());
      expect(buttons()).toHaveLength(0);
      trigger().click();
      const old = buttons()[1];
      if (root) render(latest);
      expect(buttons()[1]).toBe(old);
      old.click();
      await new Promise((resolve) => setTimeout(resolve, 0));
      expect(root ? latest : first).toHaveBeenCalledWith(
        expect.objectContaining({ choice: "letter", presenter }),
      );
      expect(document.activeElement).toBe(
        host.querySelector('td[tabindex="0"]'),
      );
      trigger().click();
      trigger().click();
      expect(document.activeElement).toBe(trigger());
      trigger().click();
      const stale = buttons()[0];
      presenter.move(1, 0, false);
      expect(buttons()).toHaveLength(0);
      stale.click();
      expect(root ? latest : first).toHaveBeenCalledTimes(1);
      presenter.draft("pending");
      trigger().click();
      expect(buttons()).toHaveLength(0);
      presenter.cancel();
      for (const ev of ["blur", "resize"]) {
        trigger().click();
        expect(buttons()).toHaveLength(2);
        window.dispatchEvent(new Event(ev));
        expect(buttons()).toHaveLength(0);
      }
      trigger().click();
      document.body.dispatchEvent(new Event("pointerdown", { bubbles: true }));
      expect(buttons()).toHaveLength(0);
      trigger().click();
      if (root) {
        render(latest, "A4 page");
        expect(buttons()).toHaveLength(0);
        trigger().click();
        expect(buttons()[0].textContent).toContain("A4 page");
        render(latest, "A4 page", "letter");
        expect(buttons()).toHaveLength(0);
        expect(document.activeElement).toBe(trigger());
        trigger().click();
        expect(buttons()[1].getAttribute("aria-checked")).toBe("true");
        render(latest, "A4 page", "letter", false);
        expect(buttons()).toHaveLength(0);
        expect(document.activeElement).toBe(trigger());
      }
    } finally {
      root?.unmount();
      off();
      host.remove();
      presenter.dispose();
    }
    expect(buttons()).toHaveLength(0);
  },
);
it("keeps a custom choice visible next to quick color buttons in WorkbookSheet", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const css = document.head.appendChild(document.createElement("style"));
  css.textContent = readFileSync(
    createRequire(import.meta.url).resolve("@dattum/dom/style.css"),
    "utf8",
  );
  const root = createRoot(host);
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
  });
  try {
    const tools = fontTools();
    const paper = {
      id: "paper",
      label: "Paper format",
      choices: [{ key: "a4", label: "A4" }],
      current: () => undefined,
      choose: vi.fn(),
    };
    flushSync(() =>
      root.render(
        <WorkbookSheet
          editor={editor}
          rows={2}
          columns={2}
          menus={{
            commands: [...tools.commands, paper],
            ribbon: [
              {
                label: "Layout",
                items: ["fill", "paper", "fontColor", "textColor"],
              },
            ],
          }}
        />,
      ),
    );
    const size = (id: string) =>
      getComputedStyle(host.querySelector('[data-command="' + id + '"]')!)
        .fontSize;
    expect(size("textColor")).toBe("0px");
    expect(size("paper")).not.toBe("0px");
    host
      .querySelector<HTMLButtonElement>('[data-command="textColor"]')!
      .click();
    expect(
      document.querySelectorAll('[role="menuitemradio"]').length,
    ).toBeGreaterThan(1);
  } finally {
    root.unmount();
    host.remove();
    css.remove();
  }
});

it("refuses heading menus after a split merge or a selection redirected by a listener", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { name: "Sheet", id: "s" },
      { name: "Other", id: "t" },
    ]),
  });
  editor.applyLayout(0, [
    { kind: "merge", sheetId: "s", row: 1, column: 1, rows: 2, columns: 2 },
  ]);
  const presenter = createWorkbookPresenter(editor);
  const off = mountWorksheet(host, {
    presenter,
    rows: 4,
    columns: 4,
    menus: true,
  });
  function context(selector: string) {
    const el = host.querySelector(selector)!;
    expect(
      el.dispatchEvent(
        new MouseEvent("contextmenu", { bubbles: true, cancelable: true }),
      ),
    ).toBe(false);
    expect(document.querySelector('[role="menu"]')).toBeNull();
  }
  try {
    context('th[data-row="1"] span');
    context('th[data-column="1"] span');
    expect(presenter.getSnapshot().selection).toEqual({ row: 0, column: 0 });
    const stop = presenter.subscribe(() => {
      stop();
      presenter.select({ row: 0, column: 0 });
    });
    context('th[data-row="3"]');
    const end = presenter.subscribe(() => {
      end();
      presenter.selectRow(0);
    });
    context('th[data-column="0"]');
  } finally {
    off();
    host.remove();
    presenter.dispose();
  }
});

it.each(["menu bar", "context menu"])(
  "returns focus to a virtual viewport from the %s before the selected cell has mounted",
  (kind) => {
    const host = document.body.appendChild(document.createElement("div"));
    const p = createWorkbookPresenter(
      createSpreadsheet({
        workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
      }),
    );
    host.className = "dattam-sheet";
    const viewport = host.appendChild(document.createElement("div"));
    viewport.className = "dattam-viewport";
    viewport.tabIndex = 0;
    const grid = viewport.appendChild(document.createElement("table"));
    const cell = grid.insertRow().insertCell();
    cell.dataset.row = "61";
    cell.dataset.column = "1";
    cell.tabIndex = -1;
    const off = bindWorksheetMenus(host, grid, p);
    const key = (key: string) =>
      document.activeElement!.dispatchEvent(
        new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }),
      );
    try {
      viewport.focus();
      if (kind === "menu bar") {
        key("F10");
        expect(document.activeElement?.getAttribute("role")).toBe("menuitem");
      } else {
        cell.dispatchEvent(
          new MouseEvent("contextmenu", {
            bubbles: true,
            cancelable: true,
            button: 2,
          }),
        );
        expect(p.getSnapshot().selection).toEqual({ row: 61, column: 1 });
        expect(document.querySelector('[role="menu"]')).toBeTruthy();
      }
      key("Escape");
      expect(document.activeElement).toBe(viewport);
    } finally {
      off();
      p.dispose();
      host.remove();
    }
  },
);
