// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  homeRibbon,
} from "@dattum/core";
import { createWorksheetToolbar, mountWorksheet } from "@dattum/dom";

it("renders Lucide artwork inside the host document and leaves custom command labels readable", async () => {
  const frame = document.body.appendChild(document.createElement("iframe"));
  const host = frame.contentDocument!.body;
  const presenter = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  const unmount = mountWorksheet(host, {
    rows: 2,
    columns: 2,
    presenter,
    menus: {
      ribbon: [...homeRibbon, { label: "Custom", items: ["custom"] }],
      commands: [{ id: "custom", label: "Custom action", run() {} }],
    },
  });
  try {
    const button = (command: string) =>
      host.querySelector<HTMLButtonElement>(
        '[data-command="' + command + '"]',
      )!;
    for (const id of homeRibbon.flatMap((g) => g.items)) {
      if (id === null) continue;
      const control = button(id);
      expect(control.title).toBeTruthy();
      expect(control.getAttribute("aria-label")).toBe(control.title);
      const icons = control.querySelectorAll("svg");
      expect(icons).toHaveLength(1);
      const svg = icons[0];
      expect(svg.ownerDocument === frame.contentDocument).toBe(true);
      expect(svg.classList.contains("lucide")).toBe(true);
      expect(svg.getAttribute("aria-hidden")).toBe("true");
      expect(svg.getAttribute("focusable")).toBe("false");
      expect(svg.querySelector("use,script,image")).toBeNull();
      expect(svg.children).toHaveLength(1);
      expect(svg.firstElementChild?.localName).toBe("path");
      expect(svg.firstElementChild?.getAttribute("d")).toMatch(/^M/);
    }
    // Include both rounded rectangles of the Copy icon in a single path.
    expect(
      button("copy").querySelector("path")!.getAttribute("d")!.match(/M/g),
    ).toHaveLength(2);
    expect(button("custom").textContent).toBe("Custom action");
    expect(button("custom").querySelector("svg")).toBeNull();
    const bold = button("bold").firstElementChild;
    button("bold").click();
    await vi.waitFor(() =>
      expect(button("bold").getAttribute("aria-pressed")).toBe("true"),
    );
    expect(button("bold").firstElementChild === bold).toBe(true);
    presenter.draft("pending");
    await vi.waitFor(() =>
      expect(button("bold").getAttribute("aria-disabled")).toBe("true"),
    );
  } finally {
    unmount();
    presenter.dispose();
    frame.remove();
  }
});

it("keeps formula icons in custom ribbons and shortens number captions with the toolbar", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const presenter = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  const commands = [
    "autoSum",
    "showFormulas",
    "currency",
    "percent",
    "groupDigits",
  ].map((id) => ({ id, label: "Custom " + id, run() {} }));
  try {
    for (const toolbar of [undefined, createWorksheetToolbar()]) {
      const unmount = mountWorksheet(host, {
        rows: 2,
        columns: 2,
        presenter,
        menus: {
          toolbar,
          commands,
          ribbon: [{ label: "Extras", items: commands.map(({ id }) => id) }],
        },
      });
      const buttons = [
        ...host.querySelectorAll<HTMLButtonElement>("[data-command]"),
      ];
      expect(buttons.map((b) => b.ariaLabel)).toEqual(
        commands.map((c) => c.label),
      );
      const labels = commands.map((c) => c.label);
      expect(buttons.map((b) => b.textContent)).toEqual(
        toolbar ? [...labels.slice(0, 2), "$", "%", ","] : labels,
      );
      expect(buttons.map((b) => !!b.querySelector("svg"))).toEqual([
        true,
        true,
        false,
        false,
        false,
      ]);
      unmount();
    }
  } finally {
    presenter.dispose();
    host.remove();
  }
});
