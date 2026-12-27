// @vitest-environment jsdom
import { it, expect } from "vitest";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createFilterView } from "@dattum/core";
import { mountFilterGrid } from "@dattum/dom";
import { FilterGrid } from "@dattum/react";
it.each(["dom", "react"])(
  "applies filters, restores focus and edits inline in %s",
  (mode) => {
    const host = document.body.appendChild(document.createElement("div"));
    const rows = [
      { id: "1", values: ["Tea"] },
      { id: "2", values: ["Cake"] },
    ];
    let notify = () => {};
    const view = createFilterView({
      fields: [{ field: "Name", type: "text" }],
      read: () => rows,
      subscribe(f) {
        notify = f;
        return () => {};
      },
      write(id, _, v) {
        rows[Number(id) - 1].values[0] = String(v);
        notify();
      },
    });
    const root = mode === "react" ? createRoot(host) : undefined;
    const dispose = root ? () => root.unmount() : mountFilterGrid(host, view);
    if (root)
      flushSync(() =>
        root.render(
          <StrictMode>
            <FilterGrid view={view} />
          </StrictMode>,
        ),
      );
    try {
      const button = host.querySelector<HTMLButtonElement>(
        '[aria-label="Filter Name"]',
      )!;
      button.click();
      const value = host.querySelector<HTMLInputElement>(
        '[aria-label="Filter value"]',
      )!;
      value.value = "Cake";
      host.querySelector<HTMLButtonElement>('button[type="submit"]')!.click();
      expect(host.querySelectorAll("td")).toHaveLength(1);
      value.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
      expect(document.activeElement).toBe(button);
      host
        .querySelector("td")!
        .dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
      const input = host.querySelector<HTMLTextAreaElement>("td textarea")!;
      input.value = "Bread";
      input.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Enter", bubbles: true }),
      );
      expect(rows[1].values[0]).toBe("Bread");
      expect(host.querySelectorAll("td")).toHaveLength(0);
      view.clear();
      expect(host.querySelectorAll("td")).toHaveLength(2);
    } finally {
      dispose();
      view.dispose();
      host.remove();
    }
  },
);
it("preserves field keys, clears sparse recycled cells and returns focus to the actual opener", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const view = createFilterView({
    fields: ["Unit  price", "Unit price"].map((field) => ({
      field,
      type: "text",
    })),
    read: () => [
      { id: "a", values: ["A", "old"] },
      { id: "b", values: ["B"].concat(new Array<string>(1)) },
    ],
    subscribe: () => () => {},
  });
  const dispose = mountFilterGrid(host, view);
  try {
    const opener = host.querySelector("button")!;
    opener.click();
    expect(host.querySelector("select")!.value).toBe("Unit  price");
    host
      .querySelector("form")!
      .dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
    expect(document.activeElement).toBe(opener);
    view.filter({ op: "equals", field: "Unit  price", value: "B" });
    expect(host.querySelectorAll("td")[1].textContent).toBe("");
  } finally {
    dispose();
    view.dispose();
    host.remove();
  }
});
