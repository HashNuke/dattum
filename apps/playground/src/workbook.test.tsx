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
    workbook: book,
    decodeMs: 1,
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
  const codec = { importXlsx: load, inputLimit: 500 };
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
    await vi.waitFor(() => expect(host.textContent).toContain("Invalid file"));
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
        '[role="grid"][aria-readonly="true"] [role="gridcell"][aria-selected="true"]',
      )?.textContent,
    ).toBe("FALSE");
    expect(host.textContent).toContain("cancelled");
    expect(host.querySelector("aside")!.textContent).toContain("B1");
  } finally {
    root.unmount();
    host.remove();
  }
});
