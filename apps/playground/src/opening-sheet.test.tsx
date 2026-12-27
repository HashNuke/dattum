// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createWorkbook } from "@dattum/core";
import { readLocalXlsx } from "./local-xlsx";
import { Downloads } from "./WorkbookPanel";

function open(activeSheetId?: string) {
  const file = {
    name: "Catalog.xlsx",
    size: 4,
    arrayBuffer: async () => new ArrayBuffer(4),
  } as File;
  const workbook = createWorkbook([
    {
      id: "74",
      name: "Orders",
      cells: [{ row: 0, column: 0, value: "Coffee" }],
    },
    {
      id: "19",
      name: "Catalog",
      cells: [{ row: 0, column: 0, value: "Cocoa" }],
    },
  ]);
  return readLocalXlsx(
    file,
    {
      inputLimit: 8,
      exportXlsx: vi.fn(),
      importXlsx: async () => ({
        workbook,
        activeSheetId,
        dialect: "strict",
        declaration: "strict",
        edition: "unknown",
        warnings: [],
        blocked: [],
        observedParts: [],
        decodeMs: 0,
        deliveryMs: 0,
      }),
    },
    new AbortController().signal,
    () => {},
  );
}

it("publishes the saved tab as the initial view without a write or undo step", async () => {
  const first = await open("19"),
    second = await open("19"),
    fallback = await open();
  try {
    expect(first.presenter.getSnapshot()).toMatchObject({
      sheetId: "19",
      revision: 0,
      canUndo: false,
      canRedo: false,
      selection: { row: 0, column: 0 },
    });
    first.presenter.activate("74");
    expect(second.presenter.getSnapshot().sheetId).toBe("19");
    expect(fallback.presenter.getSnapshot().sheetId).toBe("74");
    expect(first.source.getChangeRevision()).toBe(0);
    expect(first.getDraftRevision()).toBe(0);
    expect(first.source.getWorkbook().sheets.map((s) => s.id)).toEqual([
      "74",
      "19",
    ]);
  } finally {
    for (const doc of [first, second, fallback]) doc.presenter.dispose();
  }
});

it("rejects a stale opening ID supplied by the file adapter", async () => {
  await expect(open("missing")).rejects.toMatchObject({ code: "open" });
});

it("returns to the original opening sheet and its cursor without discarding a draft", async () => {
  const session = await open("19");
  const { presenter } = session;
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host),
    locate = vi.fn();
  const back = () =>
    [...host.querySelectorAll("button")].find(
      (b) => b.textContent === "Go to Catalog",
    );
  try {
    flushSync(() =>
      root.render(<Downloads session={session} onLocate={locate} />),
    );
    expect(host.textContent).toContain("Original opens on Catalog");
    expect(back()).toBeUndefined();
    flushSync(() => presenter.select({ row: 2, column: 0 }));
    flushSync(() => presenter.activate("74"));
    expect(back()?.disabled).toBe(false);
    flushSync(() => presenter.draft("Espresso"));
    expect(back()?.disabled).toBe(true);
    flushSync(() => back()!.click());
    expect(locate).not.toHaveBeenCalled();
    expect(presenter.getSnapshot().sheetId).toBe("74");
    flushSync(() => presenter.cancel());
    flushSync(() => back()!.click());
    expect(locate).toHaveBeenCalledOnce();
    expect(presenter.getSnapshot()).toMatchObject({
      sheetId: "19",
      selection: { row: 2, column: 0 },
      revision: 0,
      canUndo: false,
    });
    expect(back()).toBeUndefined();
  } finally {
    root.unmount();
    host.remove();
    presenter.dispose();
  }
});
