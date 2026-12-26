// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { Comparison, comparePaths } from "./Comparison";
import { replay } from "./replay";

it("rejects divergent digests and keeps partial samples on cancellation", async () => {
  const sample = await replay("core");
  let count = 0;
  const bad = await comparePaths(
    ["core", "presenter"],
    1,
    0,
    new AbortController().signal,
    () => {},
    async (path) => ({ ...sample, path, digest: String(count++) }),
  );
  expect(bad.status).toBe("failed");
  expect(bad.error).toMatch(/presenter sample 1.*digest.*1/i);
  const ctrl = new AbortController();
  const report = await comparePaths(
    ["core"],
    3,
    1,
    ctrl.signal,
    (n) => {
      if (n === 2) ctrl.abort();
    },
    replay,
  );
  expect(report.status).toBe("cancelled");
  expect(report.results).toHaveLength(1);
});
it("replays smoke cases and clears the old comparison on changes", async () => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  try {
    flushSync(() => root.render(<Comparison />));
    const choose = (label: string, value: string) => {
      const select = host.querySelector<HTMLSelectElement>(
        'select[aria-label="' + label + '"]',
      )!;
      select.value = value;
      flushSync(() =>
        select.dispatchEvent(new Event("change", { bubbles: true })),
      );
    };
    choose("Path", "presenter");
    flushSync(() => host.querySelector<HTMLButtonElement>(".run")!.click());
    await vi.waitFor(() => expect(host.textContent).toContain("passed"));
    expect(host.textContent).toContain("Download JSON");
    expect(host.textContent).toContain("Samples1");
    choose("Path", "core");
    expect(host.textContent).not.toContain("Download JSON");
  } finally {
    root.unmount();
    host.remove();
  }
});
