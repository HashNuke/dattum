// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  homeRibbon,
} from "@dattam/core";
import { mountWorksheet } from "@dattam/dom";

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
      expect(svg.children.length).toBeGreaterThan(0);
    }
    expect(button("copy").querySelector("rect")).toBeTruthy();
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
