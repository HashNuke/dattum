// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  fontTools,
  appearanceAt,
} from "@dattum/core";
import { createWorksheetToolbar, mountWorksheet } from "@dattum/dom";
import { WorksheetGrid } from "@dattum/react";

it.each(["dom", "react"])(
  "uses a single set of controls for both layouts with independent palette buttons in %s",
  async (mode) => {
    const host = document.body.appendChild(document.createElement("div"));
    const editor = createWorkbookEditor(
      createWorkbook([{ name: "Sheet", id: "s" }]),
    );
    const presenter = createWorkbookPresenter(editor);
    const toolbar = createWorksheetToolbar();
    const fonts = fontTools({ repeatColors: true });
    const choose = vi.fn();
    const props = {
      presenter,
      rows: 4,
      columns: 4,
      menus: {
        toolbar,
        bar: [toolbar.group],
        ribbon: [fonts.ribbon[1], { label: "Custom", items: ["app:paper"] }],
        commands: [
          ...fonts.commands,
          ...toolbar.commands,
          {
            id: "app:paper",
            label: "Paper",
            choices: [{ key: "a4", label: "A4" }],
            current: () => undefined,
            choose,
          },
        ],
      },
    };
    const root = mode === "react" ? createRoot(host) : undefined;
    const off = root ? () => root.unmount() : mountWorksheet(host, props);
    if (root) flushSync(() => root.render(<WorksheetGrid {...props} />));
    const surface = host.querySelector<HTMLElement>(".dattum-toolbar")!;
    const tool = (id: string) =>
      host.querySelector<HTMLButtonElement>('[data-command="' + id + '"]')!;
    const option = (label: string) =>
      document.querySelector<HTMLButtonElement>(
        '[role="menuitemradio"][aria-label="' + label + '"]',
      )!;
    const key = (key: string) =>
      document.activeElement!.dispatchEvent(
        new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }),
      );
    const a = { row: 0, column: 0, sheetId: "s" },
      b = { ...a, column: 1 };
    const wait = () => new Promise((resolve) => setTimeout(resolve, 0));
    try {
      expect(toolbar.getLayout()).toBe("compact");
      expect(surface.dataset.layout).toBe("compact");
      expect(host.querySelectorAll('[role="toolbar"]')).toHaveLength(1);
      const primary = tool("applyFill");
      expect(primary.querySelector("svg")).toBeTruthy();
      expect(primary.getAttribute("aria-label")).toMatch(/Yellow/);
      expect(primary.style.getPropertyValue("--swatch")).toBe("#FFF2A8");
      primary.focus();
      key("ArrowDown");
      expect(option("No fill").getAttribute("aria-checked")).toBe("true");
      key("Escape");
      expect(document.activeElement).toBe(tool("fillColor"));
      key("ArrowDown");
      option("Mint").click();
      await wait();
      expect(appearanceAt(editor.getWorkbook(), a)?.fill).toBe("#D8F3DE");
      expect(editor.history().undo).toBe(1);
      expect(primary.style.getPropertyValue("--swatch")).toBe("#D8F3DE");
      expect(primary.title).toMatch(/Mint/);
      presenter.select(b);
      expect(tool("fillColor").getAttribute("aria-description")).toBe(
        "No fill",
      );
      const snapshot = presenter.getSnapshot();
      host.querySelector<HTMLButtonElement>('[role="menubar"] button')!.click();
      const options = document.querySelectorAll<HTMLButtonElement>(
        '[role="menuitemcheckbox"]',
      );
      expect([...options].map((b) => b.getAttribute("aria-checked"))).toEqual([
        "true",
        "false",
      ]);
      options[1].click();
      await wait();
      expect(toolbar.getLayout()).toBe("ribbon");
      expect(surface.dataset.layout).toBe("ribbon");
      expect(tool("applyFill")).toBe(primary);
      expect(presenter.getSnapshot()).toBe(snapshot);
      primary.click();
      await wait();
      expect(appearanceAt(editor.getWorkbook(), b)?.fill).toBe("#D8F3DE");
      presenter.undo();
      expect(appearanceAt(editor.getWorkbook(), b)).toBeUndefined();
      expect(primary.title).toMatch(/Mint/);
      tool("app:paper").click();
      option("A4").click();
      await wait();
      expect(choose).toHaveBeenCalledOnce();
      const toggle = surface.querySelector<HTMLButtonElement>(".dattum-home")!;
      expect(toggle.textContent).not.toContain("Home");
      toggle.click();
      host.querySelector<HTMLButtonElement>('[role="menubar"] button')!.click();
      expect(document.querySelector('[role="menu"]')).toBeTruthy();
      toolbar.setLayout("compact");
      expect(document.querySelector('[role="menu"]')).toBeNull();
      expect(
        surface.querySelector<HTMLElement>('[role="toolbar"]')!.hidden,
      ).toBe(true);
      toggle.click();
      expect(toggle.getAttribute("aria-expanded")).toBe("true");
      expect(surface.dataset.layout).toBe("compact");
      expect(() => toolbar.setLayout("foo" as "compact")).toThrow();
    } finally {
      off();
      presenter.dispose();
      host.remove();
    }
    toolbar.setLayout("ribbon");
    expect(surface.dataset.layout).toBe("compact");
    expect(surface.isConnected).toBe(false);
  },
);

it("retains a grouped initial layout and a labeled independent custom palette", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const editor = createWorkbookEditor(
    createWorkbook([{ name: "Sheet", id: "s" }]),
  );
  const presenter = createWorkbookPresenter(editor);
  const toolbar = createWorksheetToolbar({ layout: "ribbon" });
  const off = mountWorksheet(host, {
    presenter,
    rows: 2,
    columns: 2,
    menus: {
      toolbar,
      bar: [],
      ribbon: [{ label: "Colors", items: ["textColor"] }],
      commands: fontTools().commands,
    },
  });
  try {
    expect(
      host.querySelector<HTMLDivElement>(".dattum-toolbar")!.dataset.layout,
    ).toBe("ribbon");
    const palette = host.querySelector<HTMLButtonElement>(
      '[data-command="textColor"]',
    )!;
    expect(palette.textContent).toBe("Text color");
    toolbar.setLayout("compact");
    expect(palette.isConnected).toBe(true);
    expect(host.querySelectorAll("[data-command]")).toHaveLength(1);
  } finally {
    off();
    presenter.dispose();
    host.remove();
  }
});

it("does not paint a different target if the host redirects focus", async () => {
  const host = document.body.appendChild(document.createElement("div"));
  const editor = createWorkbookEditor(
    createWorkbook([{ name: "Sheet", id: "s" }]),
  );
  const presenter = createWorkbookPresenter(editor);
  const off = mountWorksheet(host, {
    presenter,
    rows: 2,
    columns: 2,
    menus: {
      ...fontTools({ repeatColors: true }),
      toolbar: createWorksheetToolbar(),
    },
  });
  try {
    const fill = host.querySelector<HTMLButtonElement>(
      '[data-command="applyFill"]',
    )!;
    fill.focus();
    host
      .querySelector("td")!
      .addEventListener(
        "focus",
        () => presenter.select({ row: 0, column: 1 }),
        { once: true },
      );
    fill.click();
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(presenter.getSnapshot().selection.column).toBe(1);
    expect(editor.history().undo).toBe(0);
  } finally {
    off();
    presenter.dispose();
    host.remove();
  }
});
