// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { LargeSheets } from "./LargeSheets";
import { stock } from "./stock";
import { replayView } from "./view-run";

vi.mock("./stock", async (load) => {
  const actual = await load<typeof import("./stock")>();
  return { stock: vi.fn(() => actual.stock(3)) };
});
vi.mock("./view-run", () => ({ replayView: vi.fn() }));
vi.mock("../WorkbookPanel", () => ({ WorkbookView: () => null }));
vi.mock("./PreserveBenchmark", () => ({ PreserveBenchmark: () => null }));

it("loads a manual sample without adding a size to the benchmark reports", async () => {
  const host = document.createElement("div");
  const root = createRoot(host);
  try {
    flushSync(() => root.render(<LargeSheets />));
    const find = (label: string) =>
      Array.from(host.querySelectorAll("button")).find(
        (b) => b.textContent === label,
      );
    const rows = host.querySelector("select")!;
    expect(rows.value).toBe("50000");
    for (const size of [50000, 200, 100000]) {
      rows.value = String(size);
      flushSync(() =>
        rows.dispatchEvent(new Event("change", { bubbles: true })),
      );
      expect(rows.value).toBe(String(size));
      expect(find("Download JSON")).toBeUndefined();
      expect(find("Run benchmark")!.disabled).toBe(size === 200);
      if (size === 200) {
        find("Run benchmark")!.click();
        find("Load sheet")!.click();
        await vi.waitFor(() => expect(host.textContent).toContain("AZ199"));
        expect(find("Download JSON")).toBeUndefined();
      } else {
        find("Run benchmark")!.click();
        await vi.waitFor(() => expect(find("Download JSON")).toBeDefined());
      }
    }
    expect(vi.mocked(stock).mock.calls.map(([size]) => size)).toEqual([
      50000, 200, 100000,
    ]);
    expect(
      vi.mocked(replayView).mock.calls.map((args) => args[3].rows),
    ).toEqual([50000, 100000]);
  } finally {
    root.unmount();
  }
});
