// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createWorkbook } from "@dattam/core";
import { WorkbookPanel } from "./WorkbookPanel";

it("opens and inspects a typed sheet, preserving the previous session on failure or cancel", async () => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const book = createWorkbook([
    { id: "s", name: "Stock", cells: [{ row: 0, column: 1, value: false }] },
  ]);
  const result = {
    dialect: "strict",
    declaration: "strict",
    edition: "unknown",
    observedParts: [
      {
        path: "xl/workbook.xml",
        owner: "",
        id: "book",
        type: "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
        contentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
      },
    ],
    workbook: book,
    decodeMs: 1,
    deliveryMs: 0,
    warnings: ["No styles"],
    blocked: [],
  };
  let finish!: (result: unknown) => void;
  const load = vi
    .fn()
    .mockResolvedValueOnce(result)
    .mockRejectedValueOnce(Error("Invalid file"))
    .mockImplementation(
      () =>
        new Promise((resolve) => {
          finish = resolve;
        }),
    );
  const codec = { exportXlsx: vi.fn(), importXlsx: load, inputLimit: 500 };
  try {
    flushSync(() =>
      root.render(
        <WorkbookPanel codec={codec}>
          <div>sample</div>
        </WorkbookPanel>,
      ),
    );
    const open = (name: string) => {
      const input = host.querySelector("input[type=file]")!;
      Object.defineProperty(input, "files", {
        configurable: true,
        value: [
          { name, size: 10, arrayBuffer: async () => new ArrayBuffer(10) },
        ],
      });
      flushSync(() =>
        input.dispatchEvent(new Event("change", { bubbles: true })),
      );
    };
    open("Stock.xlsx");
    await vi.waitFor(() => expect(host.textContent).toContain("No styles"));
    flushSync(() => host.querySelectorAll("td")[1].click());
    expect(host.querySelector("aside")!.textContent).toContain("boolean");
    open("broken.xlsx");
    await vi.waitFor(() =>
      expect(host.textContent).toContain("Could not open this workbook"),
    );
    expect(host.textContent).toContain("Stock.xlsx");
    open("interrupted.xlsx");
    await vi.waitFor(() => expect(load).toHaveBeenCalledTimes(3));
    flushSync(() =>
      Array.from(host.querySelectorAll("button"))
        .find((b) => b.textContent === "Cancel import")!
        .click(),
    );
    finish(result);
    await new Promise((resolve) => setTimeout(resolve, 10));
    expect(
      host.querySelector(
        '[role="grid"]:not([aria-readonly="true"]) [role="gridcell"][aria-selected="true"]',
      )?.textContent,
    ).toBe("FALSE");
    expect(host.textContent).toContain("cancelled");
    expect(host.textContent).toContain("XLSX Strict");
    expect(host.textContent).toContain("Edition unknown");
    expect(host.textContent).toContain("xl/workbook.xml");
    expect(host.querySelector("aside")!.textContent).toContain("B1");
  } finally {
    root.unmount();
    host.remove();
  }
});
it("edits typed values across tabs, rejects invalid input, and undoes one revision", async () => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const workbook = createWorkbook([
    { id: "a", name: "Stock", cells: [{ row: 0, column: 0, value: 1 }] },
    { id: "b", name: "Orders" },
  ]);
  const codec = {
    exportXlsx: vi.fn(),
    importXlsx: vi.fn(async () => ({
      workbook,
      dialect: "transitional" as const,
      declaration: "undeclared" as const,
      edition: "unknown" as const,
      observedParts: [],
      decodeMs: 1,
      deliveryMs: 0,
      warnings: [],
      blocked: [],
    })),
    inputLimit: 500,
  };
  try {
    flushSync(() =>
      root.render(<WorkbookPanel codec={codec}>sample</WorkbookPanel>),
    );
    const file = host.querySelector("input[type=file]")!;
    Object.defineProperty(file, "files", {
      value: [
        {
          name: "sample.xlsx",
          size: 5,
          arrayBuffer: async () => new ArrayBuffer(5),
        },
      ],
    });
    flushSync(() => file.dispatchEvent(new Event("change", { bubbles: true })));
    await vi.waitFor(() =>
      expect(host.textContent).toContain("Opened locally"),
    );
    const button = (name: string) =>
      flushSync(() =>
        Array.from(host.querySelectorAll("button"))
          .find((b) => b.textContent === name)!
          .click(),
      );
    const edit = (text: string) => {
      const field = host.querySelector<HTMLTextAreaElement>(
        '[aria-label="Cell value"]',
      )!;
      flushSync(() => {
        Object.getOwnPropertyDescriptor(
          HTMLTextAreaElement.prototype,
          "value",
        )!.set!.call(field, text);
        field.dispatchEvent(new Event("input", { bubbles: true }));
      });
      button("Apply");
    };
    edit("invalid");
    expect(host.textContent).toContain("decimal");
    edit("18");
    button("Orders");
    edit("=hello\nthere");
    expect(host.querySelector("td")?.textContent).toBe("=hello ↵ there");
    button("Stock");
    expect(host.querySelector("td")?.textContent).toBe("18");
    button("Orders");
    expect(host.querySelector("textarea")?.value).toBe("=hello\nthere");
    button("Stock");
    button("Undo");
    button("Orders");
    expect(host.querySelector("td")?.textContent).toBe("");
  } finally {
    root.unmount();
    host.remove();
  }
});
