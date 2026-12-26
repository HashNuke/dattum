// @vitest-environment jsdom
import { it, expect } from "vitest";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import { DataGrid, RecordGrid } from "@dattam/react";
import { mountRecords } from "@dattam/dom";
import { createDataGrid, createRecordPresenter } from "@dattam/core";
const config = {
  strict: true,
  columns: [
    { field: "qty", type: "number", title: "Quantity", min: 0 },
    { field: "active", type: "boolean", title: "Active", nullable: true },
    { field: "date", type: "date", title: "Due", nullable: true },
    {
      field: "status",
      type: "singleSelect",
      title: "Status",
      options: [
        { id: "s", label: "Sent" },
        { id: "b", label: "Backlog" },
      ],
    },
  ],
  rows: [
    { id: "a", qty: 10, active: null, date: "2026-04-04", status: "s" },
    { id: "b", qty: 2, active: true, date: null, status: "b" },
  ],
} as const;
for (const mode of ["dom", "react", "preset"])
  it(
    mode + " renders native editors, preserves invalid text and undoes paste",
    () => {
      const host = document.createElement("div");
      document.body.append(host);
      const grid = createDataGrid(config),
        presenter = createRecordPresenter(grid);
      function mount() {
        if (mode === "dom") return mountRecords(host, presenter);
        const root = createRoot(host);
        flushSync(() =>
          root.render(
            mode === "preset" ? (
              <DataGrid initialConfig={config} />
            ) : (
              <RecordGrid presenter={presenter} />
            ),
          ),
        );
        return () => root.unmount();
      }
      mount()();
      const release = mount();
      const cell = (n: number) => host.querySelectorAll("td")[n];
      const input = () => host.querySelector("input")!;
      const click = (name: string) =>
        Array.from(host.querySelectorAll("button"))
          .find((b) => b.textContent === name)!
          .click();
      const edit = (text: string) => {
        input().value = text;
        input().dispatchEvent(new Event("input", { bubbles: true }));
      };
      edit("12 units");
      click("Apply");
      expect(host.querySelector("[role=alert]")!.textContent).toContain("qty");
      expect(input().value).toBe("12 units");
      input().dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
      expect(input().value).toBe("10");
      edit("12");
      click("Apply");
      expect(cell(0).textContent).toBe("12");
      cell(1).click();
      expect(input().type).toBe("checkbox");
      expect(input().indeterminate).toBe(true);
      input().click();
      expect(cell(1).textContent).toBe("true");
      cell(2).click();
      expect(input().type).toBe("date");
      click("Clear");
      expect(cell(2).textContent).toBe("");
      cell(3).click();
      const select = host.querySelector("select")!;
      select.value = "b";
      select.dispatchEvent(new Event("change", { bubbles: true }));
      expect(cell(3).textContent).toBe("Backlog");
      cell(0).click();
      const paste = new Event("paste", { bubbles: true, cancelable: true });
      Object.defineProperty(paste, "clipboardData", {
        value: { types: ["text/plain"], getData: () => "5\tFALSE\n8\tTRUE" },
      });
      cell(0).dispatchEvent(paste);
      expect(cell(4).textContent).toBe("8");
      click("Undo");
      expect(cell(4).textContent).toBe("2");
      release();
      presenter.dispose();
      host.remove();
    },
  );
it("preserves multiline values, avoids form submission and does not clear partial dates", () => {
  const host = document.createElement("form");
  const grid = createDataGrid({
    strict: true,
    columns: [
      { field: "name", type: "text", title: "Name" },
      { field: "date", type: "date", title: "Date", nullable: true },
    ],
    rows: [{ id: "a", name: "sam\ndoe", date: "2026-03-03" }],
  });
  const p = createRecordPresenter(grid);
  const release = mountRecords(host, p);
  const text = host.querySelector<HTMLTextAreaElement>("textarea")!;
  expect(text?.value).toBe("sam\ndoe");
  expect(
    text.dispatchEvent(
      new KeyboardEvent("keydown", {
        key: "Enter",
        bubbles: true,
        cancelable: true,
      }),
    ),
  ).toBe(false);
  host.querySelectorAll("td")[1].click();
  const date = host.querySelector("input")!;
  date.value = "";
  Object.defineProperty(date, "validity", { value: { badInput: true } });
  date.dispatchEvent(new Event("change", { bubbles: true }));
  expect(grid.getState().revision).toBe(0);
  release();
  p.dispose();
});
it("coalesces keyboard date entry and ignores clipboard events on sort buttons", () => {
  const host = document.createElement("div"),
    g = createDataGrid(config),
    p = createRecordPresenter(g),
    stop = mountRecords(host, p);
  const paste = new Event("paste", { bubbles: true, cancelable: true });
  Object.defineProperty(paste, "clipboardData", {
    value: { types: ["text/plain"], getData: () => "5" },
  });
  host.querySelector("th button")!.dispatchEvent(paste);
  expect(g.getState().revision).toBe(0);
  host.querySelectorAll("td")[2].click();
  const date = host.querySelector("input")!;
  for (const year of ["0002", "0020", "0202", "2027"]) {
    date.value = year + "-04-04";
    date.dispatchEvent(new Event("input", { bubbles: true }));
    date.dispatchEvent(new Event("change", { bubbles: true }));
  }
  expect(g.getState().revision).toBe(0);
  date.dispatchEvent(
    new KeyboardEvent("keydown", { key: "Enter", bubbles: true }),
  );
  expect(g.getState().revision).toBe(1);
  g.undo();
  expect(date.value).toBe("2026-04-04");
  stop();
  p.dispose();
});
