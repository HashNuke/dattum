// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import type { ReactNode } from "react";
import { AgentTools } from "../AgentTools";
import { FormulaPanel } from "../FormulaPanel";
import { Formatting } from "../Formatting";
import { DataMeasurements } from "../DataMeasurements";
import { PivotBenchmark } from "./PivotBenchmark";
import { queryWorkload } from "../agent-tools";
import { formatWorkload } from "../formatting";

vi.mock("@dattum/react", () => ({ WorksheetGrid: () => null }));
vi.mock("../agent-tools", async (load) => {
  const actual = await load<typeof import("../agent-tools")>();
  return {
    ...actual,
    queryWorkload: vi.fn((_rows: number, signal: AbortSignal) =>
      actual.queryWorkload(200, signal),
    ),
  };
});
vi.mock("../formatting", async (load) => ({
  ...(await load<typeof import("../formatting")>()),
  formatWorkload: vi.fn(() => {
    throw Error("unexpected workload");
  }),
}));

const jobs: FakeWorker[] = [];
class FakeWorker {
  constructor() {
    jobs.push(this);
  }
  terminate = vi.fn();
  postMessage = vi.fn();
  onerror?: () => void;
}

const cleanups: (() => void)[] = [];
function mount(node: ReactNode) {
  const view = document.createElement("div");
  const root = createRoot(view);
  cleanups.push(() => root.unmount());
  flushSync(() => root.render(node));
  const click = (label: string) => {
    const button = Array.from(view.querySelectorAll("button")).find(
      (b) => b.textContent === label,
    );
    expect(button?.disabled, label).toBe(false);
    flushSync(() => button!.click());
  };
  return { view, click };
}

afterEach(() => {
  cleanups.splice(0).forEach((dispose) => dispose());
  jobs.length = 0;
  vi.unstubAllGlobals();
});

it.each([
  [
    <FormulaPanel />,
    "Run calculation",
    "Cancel calculation",
    "Cancelled",
    "Calculation failed",
  ],
  [
    <PivotBenchmark />,
    "Run pivot benchmark",
    "Cancel benchmark",
    "Benchmark cancelled",
    "Benchmark failed",
  ],
  [
    <DataMeasurements kind="clear" />,
    "Measure clear with 50000 rows",
    "Cancel measurement",
    "Canceled",
    "Measurement failed.",
  ],
  [
    <DataMeasurements kind="table" />,
    "Measure table with 100000 rows",
    "Cancel measurement",
    "Canceled",
    "Measurement failed.",
  ],
] as const)(
  "cancels and retries %s without starting a browser worker",
  (node, run, cancel, cancelled, failed) => {
    vi.stubGlobal("Worker", FakeWorker);
    const { view, click } = mount(node);
    click(run);
    expect(jobs[0].postMessage).toHaveBeenCalledOnce();
    click(cancel);
    expect(jobs[0].terminate).toHaveBeenCalledOnce();
    expect(view.textContent).toContain(cancelled);
    click(run);
    flushSync(() => jobs[0].onerror!());
    expect(view.textContent).not.toContain(failed);
    flushSync(() => jobs[1].onerror!());
    expect(view.textContent).toContain(failed);
    click(run);
    expect(jobs[2].postMessage).toHaveBeenCalledOnce();
  },
);

it("cancels a queued format measurement before constructing its sheet", async () => {
  let next: FrameRequestCallback | undefined;
  vi.stubGlobal("requestAnimationFrame", (fn: FrameRequestCallback) => {
    next = fn;
    return 1;
  });
  const { view, click } = mount(<Formatting />);
  click("Measure formatting");
  click("Stop measurement");
  next!(0);
  await Promise.resolve();
  expect(formatWorkload).not.toHaveBeenCalled();
  expect(view.textContent).toContain("Cancelled");
});

it("cancels a deferred scan and retries it on a small fixture", async () => {
  const { view, click } = mount(<AgentTools />);
  click("Run scans");
  click("Cancel scans");
  await vi.waitFor(() => expect(view.textContent).toContain("cancelled"));
  click("Run scans");
  await vi.waitFor(() =>
    expect(view.querySelector("[data-report]")?.textContent).toContain(
      "200 scanned",
    ),
  );
  expect(queryWorkload).toHaveBeenCalledTimes(2);
});
