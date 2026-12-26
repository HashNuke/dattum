// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { BenchmarkPanel } from "./Panel";

it("runs a headless case, cancels and replays without mounting benchmark rows", async () => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  try {
    flushSync(() => root.render(<BenchmarkPanel />));
    const find = (text: string) =>
      Array.from(host.querySelectorAll("button")).find(
        (b) => b.textContent === text,
      )!;
    const choose = (label: string, value: string) => {
      const select = host.querySelector<HTMLSelectElement>(
        'select[aria-label="' + label + '"]',
      )!;
      select.value = value;
      flushSync(() =>
        select.dispatchEvent(new Event("change", { bubbles: true })),
      );
    };
    choose("Scenario", "core.create");
    flushSync(() => find("Run benchmark").click());
    flushSync(() => find("Cancel").click());
    await vi.waitFor(() => expect(host.textContent).toContain("cancelled"));
    flushSync(() => find("Run benchmark").click());
    await vi.waitFor(() => expect(host.textContent).toContain("passed"));
    expect(find("Download JSON")).toBeTruthy();
    choose("Rows", "50000");
    expect(find("Download JSON")).toBeUndefined();
    expect(host.textContent).not.toContain("All checks passed");
    flushSync(() => find("Run benchmark").click());
    await vi.waitFor(() => expect(host.textContent).toContain("skipped"));
    expect(host.querySelectorAll('[role="gridcell"]')).toHaveLength(0);
  } finally {
    root.unmount();
    host.remove();
  }
});
