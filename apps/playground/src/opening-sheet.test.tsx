// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import type { XlsxImport } from "@dattum/xlsx";
import { createWorkbook } from "@dattum/core";
import { readLocalXlsx } from "./local-xlsx";
import { Downloads } from "./WorkbookPanel";
import { save } from "./save";

vi.mock("./save", () => ({ save: vi.fn() }));

function open(
  activeSheetId?: string,
  sheetDimensions?: XlsxImport["sheetDimensions"],
) {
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
        ...(sheetDimensions && { sheetDimensions }),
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

async function download(sheetDimensions?: XlsxImport["sheetDimensions"]) {
  const session = await open("19", sheetDimensions);
  const { presenter } = session;
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const click = (label: string) =>
    flushSync(() =>
      [...host.querySelectorAll("button")]
        .find((b) => b.textContent === label)!
        .click(),
    );
  const bytes = new ArrayBuffer(12);
  let finish!: () => void;
  vi.mocked(save).mockClear();
  vi.mocked(session.write)
    .mockResolvedValue(bytes)
    .mockImplementationOnce(
      () =>
        new Promise((resolve) => {
          finish = () => resolve(bytes);
        }),
    );
  flushSync(() => root.render(<Downloads session={session} />));
  click("Download data-only copy");
  return {
    host,
    session,
    presenter,
    click,
    bytes,
    finish: () => finish(),
    dispose() {
      root.unmount();
      host.remove();
      presenter.dispose();
    },
  };
}

it("reports and captures the tab at confirmation even if the user navigates while writing", async () => {
  const { host, session, presenter, click, finish, bytes, dispose } =
    await download();
  const preview = () => host.querySelector(".copy-loss")?.textContent;
  try {
    expect(preview()).toContain("The copy opens on Catalog");
    flushSync(() => presenter.activate("74"));
    expect(preview()).toContain("The copy opens on Orders");
    click("Confirm download");
    expect(session.write).toHaveBeenCalledExactlyOnceWith(
      session.source.getWorkbook(),
      expect.objectContaining({ mode: "data-only", activeSheetId: "74" }),
    );
    flushSync(() => presenter.activate("19"));
    expect(preview()).toContain("The copy opens on Orders");
    finish();
    await vi.waitFor(() =>
      expect(save).toHaveBeenCalledExactlyOnceWith(bytes, "workbook-data.xlsx"),
    );
    expect(presenter.getSnapshot().sheetId).toBe("19");
    expect(session.source.getChangeRevision()).toBe(0);
    click("Download original");
    expect(save).toHaveBeenLastCalledWith(session.original, "original.xlsx");
  } finally {
    dispose();
  }
});

it.each(["undo", "cancel"])(
  "discards a stale copy after a subsequent draft and %s",
  async (action) => {
    const { host, presenter, click, finish, dispose } = await download();
    try {
      click("Confirm download");
      flushSync(() => {
        presenter.draft("Mocha");
        if (action === "undo") {
          expect(presenter.commit()).toBe(true);
          presenter.undo();
        } else presenter.cancel();
      });
      finish();
      await vi.waitFor(() =>
        expect(host.textContent).not.toContain("Writing copy"),
      );
      expect(save).not.toHaveBeenCalled();
      expect(host.textContent).toContain("Workbook changed");
      click("Confirm download");
      await vi.waitFor(() => expect(save).toHaveBeenCalledOnce());
    } finally {
      dispose();
    }
  },
);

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

it.each(["valid", "invalid", "absent", "legacy"] as const)(
  "reviews the %s declaration on another worksheet before making a data copy",
  async (status) => {
    const rebuild = status === "valid" || status === "invalid";
    const reports: XlsxImport["sheetDimensions"] =
      status === "legacy"
        ? undefined
        : [
            {
              sheetId: "74",
              cellRecords: "A1",
              declaration:
                status === "invalid"
                  ? { status, reason: "malformed" }
                  : status === "valid"
                    ? { status, ref: "A1" }
                    : { status },
            },
            {
              sheetId: "19",
              cellRecords: "A1",
              declaration: { status: "absent" },
            },
          ];
    const { host, session, click, finish, dispose } = await download(reports);
    try {
      const preview = host.querySelector(".copy-loss")!.textContent!;
      expect(
        preview.includes("rebuilds saved ranges from exported cells"),
      ).toBe(rebuild);
      click("Confirm download");
      const [book, options] = vi.mocked(session.write).mock.calls[0];
      expect(book).toBe(session.source.getWorkbook());
      expect(options.includeSheetDimensions ?? false).toBe(rebuild);
      expect(options.activeSheetId).toBe("19");
      finish();
      await vi.waitFor(() => expect(save).toHaveBeenCalledOnce());
    } finally {
      dispose();
    }
  },
);
