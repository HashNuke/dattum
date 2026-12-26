import { address, readStoredCell, type WorkbookEditor } from "@dattam/core";
import { cellBound, type Metric, type ViewReport } from "./compare";
import type { SheetSession } from "../WorkbookPanel";

/** A frame callback bounds time to the next rendering opportunity, not physical paint. */
function frame(signal: AbortSignal) {
  return new Promise<void>((resolve, reject) => {
    signal.throwIfAborted();
    const id = requestAnimationFrame(() => {
      signal.removeEventListener("abort", stop);
      resolve();
    });
    function stop() {
      cancelAnimationFrame(id);
      reject(signal.reason);
    }
    signal.addEventListener("abort", stop, { once: true });
  });
}

/** Exercise the mounted controls so the cost includes React and the viewport. */
export async function replayView(
  host: HTMLElement,
  session: SheetSession,
  editor: WorkbookEditor,
  report: ViewReport,
  signal: AbortSignal,
  progress: (text: string) => void,
) {
  const { rows, environment, preset, timings } = report;
  const clock = () => performance.now();
  const viewport = host.querySelector<HTMLElement>(".sheet-window")!;
  const input = host.querySelector<HTMLInputElement>(".jump input")!;
  const field = host.querySelector("textarea")!;
  const apply = host.querySelector<HTMLButtonElement>(".formula-bar button")!;
  const selected = () =>
    viewport.querySelector<HTMLElement>("td[aria-selected]");
  const target = "AZ" + (rows - 1);
  await frame(signal);
  const mount = clock() - session.started;
  selected()?.focus({ preventScroll: true });
  if (document.activeElement !== selected())
    throw Error("A1 cannot receive focus");
  report.gridWidth = viewport.clientWidth;
  report.gridHeight = viewport.clientHeight;
  report.bound = cellBound(report.gridWidth, report.gridHeight);
  function check() {
    signal.throwIfAborted();
    const v = environment.viewport!;
    if (
      v.width !== innerWidth ||
      v.height !== innerHeight ||
      v.scale !== devicePixelRatio ||
      report.gridWidth !== viewport.clientWidth ||
      report.gridHeight !== viewport.clientHeight
    )
      throw Error("Viewport changed during replay");
    const count = viewport.querySelectorAll("td").length;
    const nodes = host.querySelectorAll("aside *").length;
    if (!count || count > report.bound || !!nodes !== report.inspector)
      throw Error("Unexpected mounted nodes");
    report.mounted = Math.max(report.mounted, count);
    report.inspectorNodes = Math.max(report.inspectorNodes, nodes);
  }
  function verify(value: number) {
    check();
    const { book, selection } = session.presenter.getSnapshot();
    if (
      address(selection) !== target ||
      readStoredCell(book.sheets[0], selection) !== value ||
      document.activeElement !== selected() ||
      selected()?.textContent !== String(value) ||
      viewport.scrollTop <= 0 ||
      viewport.scrollLeft <= 0
    )
      throw Error(
        "Unexpected selection, scroll position or value at " + target,
      );
  }
  if (selected()?.tabIndex !== 0 || selected()?.textContent !== "item-1")
    throw Error("A1 is unavailable");
  check();
  timings.mount = [mount];
  const standard = preset === "standard";
  let expected = 3 * (rows - 1);
  for (let i = standard ? -5 : 0; i < (standard ? 30 : 1); i++) {
    progress(
      i < 0
        ? "Warmup " + (i + 6) + " / 5"
        : "Sample " + (i + 1) + " / " + (standard ? 30 : 1),
    );
    const record = (key: Metric, ms: number) => {
      if (i >= 0) (timings[key] ??= []).push(ms);
    };
    async function jump(key: "jump" | "return", text: string) {
      input.value = text;
      const start = clock();
      input.form!.requestSubmit();
      await frame(signal);
      record(key, clock() - start);
    }
    // Every sample starts at A1, even after the preceding return check.
    if (i !== (standard ? -5 : 0)) {
      input.value = "A1";
      input.form!.requestSubmit();
      await frame(signal);
      if (selected()?.textContent !== "item-1") throw Error("Reset failed");
      check();
    }
    await jump("jump", target);
    verify(expected);
    expected = expected === -7 ? -8 : -7;
    // Use the native setter so the input event follows the same React path as typing.
    Object.getOwnPropertyDescriptor(
      HTMLTextAreaElement.prototype,
      "value",
    )!.set!.call(field, String(expected));
    field.dispatchEvent(new Event("input", { bubbles: true }));
    await frame(signal);
    if (apply.disabled) throw Error("Draft rejected");
    let publication: number | undefined, mutation: number | undefined;
    const observer = new MutationObserver(() => {
      mutation ??= clock();
    });
    observer.observe(selected()!, {
      childList: true,
      characterData: true,
      subtree: true,
    });
    const stop = editor.subscribe(() => {
      publication ??= clock();
    });
    try {
      const start = clock();
      apply.click();
      record("dispatch", clock() - start);
      await frame(signal);
      record("editFrame", clock() - start);
      if (publication === undefined || mutation === undefined)
        throw Error("Missing edit observation");
      record("publication", publication - start);
      record("mutation", mutation - start);
    } finally {
      stop();
      observer.disconnect();
    }
    verify(expected);
    const start = clock();
    viewport.scrollTop = 0;
    viewport.scrollLeft = 0;
    do {
      await frame(signal);
    } while (
      viewport.querySelector("td")?.textContent !== "item-1" &&
      clock() - start < 3000
    );
    record("scroll", clock() - start);
    check();
    if (
      viewport.scrollTop ||
      viewport.scrollLeft ||
      viewport.querySelector("td")?.textContent !== "item-1"
    )
      throw Error("Scroll did not reach A1");
    // Go would reselect the target and mask a lost selection during scroll.
    const { book, selection } = session.presenter.getSnapshot();
    if (
      address(selection) !== target ||
      readStoredCell(book.sheets[0], selection) !== expected
    )
      throw Error("Offscreen selection or value changed");
    await jump("return", target);
    verify(expected);
  }
  report.digest = target + "=" + expected + "@" + editor.getWorkbook().revision;
  report.status = "passed";
}
