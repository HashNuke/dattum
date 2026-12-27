// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import type { ImportedSession } from "./local-xlsx";
import { InspectFile } from "./FileContents";

it("drops a pending inspection if a same-name import replaces the session", () => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const dialog = HTMLDialogElement.prototype;
  const original = dialog.showModal;
  dialog.showModal = function () {
    this.open = true;
  };
  const signals: AbortSignal[] = [];
  const inspect = vi.fn(
    (_bytes: ArrayBuffer, options?: { signal?: AbortSignal }) => {
      signals.push(options!.signal!);
      return new Promise<never>(() => {});
    },
  );
  const make = () =>
    ({
      name: "same.xlsx",
      original: new ArrayBuffer(4),
      observedParts: [],
    }) as unknown as ImportedSession;
  const current = make();
  const render = (session: ImportedSession) =>
    flushSync(() =>
      root.render(<InspectFile session={session} inspect={inspect} />),
    );
  try {
    render(current);
    flushSync(() => host.querySelector("button")!.click());
    expect(document.querySelector("dialog")?.open).toBe(true);
    render(make());
    expect(signals[0].aborted).toBe(true);
    expect(document.querySelector("dialog")).toBeNull();
    render(current);
    expect(document.querySelector("dialog")).toBeNull();
    expect(inspect).toHaveBeenCalledTimes(1);
  } finally {
    root.unmount();
    host.remove();
    dialog.showModal = original;
  }
});
