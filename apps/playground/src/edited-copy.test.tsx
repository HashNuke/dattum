// @vitest-environment jsdom
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { StrictMode } from "react";
import { createWorkbook } from "@dattum/core";
import { it, expect, vi } from "vitest";
import type {
  preparePreservedXlsx,
  XlsxPreservationResult,
} from "@dattum/xlsx/preserve";
import { readLocalXlsx } from "./local-xlsx";
import { Downloads } from "./WorkbookPanel";
import { save } from "./save";

vi.mock("./save", () => ({ save: vi.fn() }));
const approved: XlsxPreservationResult = {
  status: "ready",
  dialect: "strict",
  changedCells: 1,
  editedSheets: 1,
  changedParts: 2,
  retainedParts: 5,
  removedCaches: 1,
  recalculation: true,
  sourceLocation: true,
  documentIds: true,
  bytes: new ArrayBuffer(16),
  decodeMs: 1,
  compareMs: 2,
  rewriteMs: 3,
  verifyMs: 4,
  deliveryMs: 1,
};
async function fixture(
  worker: typeof preparePreservedXlsx,
  blocked: string[] = [],
  multiple = false,
  activeSheetId?: string,
) {
  const file = {
    name: "Orders.xlsx",
    size: 4,
    arrayBuffer: async () => new ArrayBuffer(4),
  } as File;
  return readLocalXlsx(
    file,
    {
      inputLimit: 100,
      exportXlsx: vi.fn(),
      preparePreservedXlsx: worker,
      importXlsx: async () => ({
        activeSheetId,
        dialect: "strict",
        declaration: "strict",
        edition: "unknown",
        warnings: [],
        observedParts: [],
        blocked,
        deliveryMs: 1,
        decodeMs: 1,
        workbook: createWorkbook([
          { id: "s", name: "Orders", cells: [{ row: 0, column: 1, value: 8 }] },
          ...(multiple
            ? [
                {
                  id: "t",
                  name: "Private",
                  cells: [{ row: 1, column: 0, value: " Tea" }],
                },
              ]
            : []),
        ]),
      }),
    },
    new AbortController().signal,
    () => {},
  );
}
function panel() {
  vi.clearAllMocks();
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const button = (label: string) =>
    [...host.querySelectorAll("button")].find((b) => b.textContent === label);
  function click(label: string) {
    const b = button(label);
    expect(b, label).toBeTruthy();
    b!.focus();
    flushSync(() => b!.click());
  }
  return {
    host,
    button,
    click,
    show: (session: Awaited<ReturnType<typeof fixture>>) =>
      flushSync(() =>
        root.render(
          <StrictMode>
            <Downloads session={session} />
          </StrictMode>,
        ),
      ),
    close: () => {
      root.unmount();
      host.remove();
    },
  };
}
it.each([
  { original: "t", active: "s", source: "Private", copy: "Orders" },
  { original: undefined, active: "t", source: "Orders", copy: "Private" },
])(
  "distinguishes the original opening sheet $source from data-only target $copy",
  async ({ original, active, source, copy }) => {
    const session = await fixture(async () => approved, [], true, original);
    const ui = panel();
    try {
      session.presenter.activate(active);
      ui.show(session);
      ui.click("Check edited copy");
      await vi.waitFor(() =>
        expect(ui.button("Download edited copy")).toBeTruthy(),
      );
      ui.click("Download data-only copy");
      const review = ui.host.querySelector(
        '[aria-label="Edited copy"] [role="status"]',
      )!;
      expect(review.textContent).toContain(
        "The edited copy opens on " + source + ".",
      );
      expect(ui.host.querySelector(".copy-loss")?.textContent).toContain(
        "The copy opens on " + copy + ".",
      );
      expect(save).not.toHaveBeenCalled();
    } finally {
      ui.close();
      session.presenter.dispose();
    }
  },
);

it.each([
  [1, "1 saved worksheet range kept."],
  [2, "2 saved worksheet ranges kept."],
] as const)(
  "shows %i verified ranges only while the copy is ready",
  async (count, message) => {
    const session = await fixture(
      async () => ({
        ...approved,
        retainedSheetDimensions: count,
      }),
      [],
      true,
    );
    const ui = panel();
    try {
      ui.show(session);
      const status = () =>
        ui.host.querySelector('[aria-label="Edited copy"] [role="status"]')!
          .textContent;
      ui.click("Check edited copy");
      await vi.waitFor(() =>
        expect(ui.button("Download edited copy")).toBeTruthy(),
      );
      expect(status()).toContain(message);
      expect(status()).not.toContain("Private");
      ui.click("Close review");
      expect(status()).not.toContain("worksheet range");
      expect(save).not.toHaveBeenCalled();
    } finally {
      ui.close();
      session.presenter.dispose();
    }
  },
);

it("announces quantities, cache loss and private metadata before a separate confirmation", async () => {
  const worker = vi
    .fn<typeof preparePreservedXlsx>()
    .mockResolvedValue(approved);
  const session = await fixture(worker),
    ui = panel();
  try {
    ui.show(session);
    ui.click("Check edited copy");
    expect(document.activeElement).toBe(ui.button("Cancel check"));
    await vi.waitFor(() =>
      expect(ui.button("Download edited copy")).toBeTruthy(),
    );
    const status = ui.host.querySelector(
      '[aria-label="Edited copy"] [role="status"]',
    )!;
    expect(status.textContent).toContain("1 cell changed on 1 sheet");
    expect(status.textContent).not.toContain("Shared labels");
    expect(status.textContent).not.toContain("worksheet range");
    expect(status.textContent).toContain("2 parts updated");
    expect(status.textContent).toContain("5 kept byte for byte");
    expect(status.textContent).toContain("Repacked as ZIP32");
    expect(status.textContent).toContain("1 saved formula result removed");
    expect(status.textContent).toContain("file location and document IDs");
    expect(save).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(ui.button("Close review"));
    ui.click("Download edited copy");
    expect(save).toHaveBeenCalledWith(
      approved.bytes,
      "workbook-edited-strict.xlsx",
    );
    expect(ui.button("Download edited copy")).toBeUndefined();
    expect(document.activeElement).toBe(ui.button("Check edited copy"));
    expect(status.textContent).toContain("Download started");
    ui.click("Download original");
    expect(save).toHaveBeenLastCalledWith(session.original, "original.xlsx");
  } finally {
    ui.close();
    session.presenter.dispose();
  }
});
it.each([
  [
    5,
    1,
    true,
    "Shared labels increased from 4 to 5. Updated 1 label reference.",
  ],
  [
    3,
    2,
    true,
    "Shared labels decreased from 4 to 3. Updated 2 label references.",
  ],
  [4, 0, true, "Updated the shared labels. No label references moved."],
  [4, 1, false, "Reused existing labels. Updated 1 label reference."],
] as const)(
  "distinguishes one visible edit from the shared label changes %#",
  async (entries, reindexedCells, tableChanged, detail) => {
    const worker = vi.fn<typeof preparePreservedXlsx>().mockResolvedValue({
      ...approved,
      sharedStrings: {
        references: 6,
        originalEntries: 4,
        entries,
        reindexedCells,
        tableChanged,
      },
    });
    const session = await fixture(worker);
    const ui = panel();
    try {
      ui.show(session);
      ui.click("Check edited copy");
      await vi.waitFor(() =>
        expect(ui.button("Download edited copy")).toBeTruthy(),
      );
      const status = ui.host.querySelector(
        '[aria-label="Edited copy"] [role="status"]',
      )!;
      expect(status.textContent).toContain("1 cell changed on 1 sheet");
      expect(status.textContent).toContain(detail);
      expect(save).not.toHaveBeenCalled();
    } finally {
      ui.close();
      session.presenter.dispose();
    }
  },
);

it("keeps other export choices separate across drafts, refusal, cancellation and replacement", async () => {
  const worker = vi
    .fn<typeof preparePreservedXlsx>()
    .mockResolvedValueOnce({ status: "refused", reason: "edit", deliveryMs: 0 })
    .mockResolvedValueOnce({ status: "unchanged", deliveryMs: 1 })
    .mockImplementation(() => new Promise(() => {}));
  const first = await fixture(worker),
    second = await fixture(worker, ["Blocked"]),
    ui = panel();
  try {
    ui.show(first);
    flushSync(() => first.presenter.draft("new"));
    expect(ui.button("Check edited copy")?.disabled).toBe(true);
    flushSync(() => first.presenter.cancel());
    ui.click("Check edited copy");
    await vi.waitFor(() =>
      expect(ui.host.textContent).toContain(
        "existing numbers, booleans and plain text",
      ),
    );
    expect(ui.button("Download data-only copy")?.disabled).toBe(false);
    ui.click("Check edited copy");
    await vi.waitFor(() =>
      expect(ui.host.textContent).toContain("No changes to save"),
    );
    ui.click("Check edited copy");
    ui.click("Cancel check");
    expect(worker.mock.calls[2][2]?.signal?.aborted).toBe(true);
    expect(document.activeElement).toBe(ui.button("Check edited copy"));
    ui.click("Check edited copy");
    ui.show(second);
    expect(worker.mock.calls[3][2]?.signal?.aborted).toBe(true);
    expect(ui.button("Download data-only copy")?.disabled).toBe(true);
    expect(ui.button("Download original")?.disabled).toBe(false);
    expect(save).not.toHaveBeenCalled();
  } finally {
    ui.close();
    first.presenter.dispose();
    second.presenter.dispose();
  }
});

it("identifies a specific label that needs correcting and offers a keyboard action", async () => {
  const worker = vi.fn<typeof preparePreservedXlsx>().mockResolvedValue({
    status: "refused",
    reason: "edit",
    textIssue: { sheetIndex: 0, row: 1, column: 0, kind: "edgeSpace" },
    deliveryMs: 1,
  });
  const session = await fixture(worker);
  const ui = panel();
  try {
    ui.show(session);
    ui.click("Check edited copy");
    await vi.waitFor(() =>
      expect(ui.host.textContent).toContain(
        "A2 starts or ends with whitespace",
      ),
    );
    expect(ui.button("Download edited copy")).toBeUndefined();
    expect(document.activeElement).toBe(ui.button("Check edited copy"));
    ui.click("Go to A2");
    expect(session.presenter.getSnapshot().selection).toEqual({
      row: 1,
      column: 0,
    });
    expect(save).not.toHaveBeenCalled();
  } finally {
    ui.close();
    session.presenter.dispose();
  }
});

it("identifies which sheet owns the correction after the user switches sheets", async () => {
  const worker = vi.fn<typeof preparePreservedXlsx>().mockResolvedValue({
    status: "refused",
    reason: "edit",
    textIssue: { sheetIndex: 1, row: 1, column: 0, kind: "edgeSpace" },
    deliveryMs: 1,
  });
  const session = await fixture(worker, [], true);
  const ui = panel();
  try {
    ui.show(session);
    ui.click("Check edited copy");
    await vi.waitFor(() =>
      expect(ui.host.textContent).toContain(
        "Sheet 2, A2 starts or ends with whitespace",
      ),
    );
    expect(ui.host.textContent).not.toContain("Private");
    ui.click("Go to Sheet 2, A2");
    expect(session.presenter.getSnapshot()).toMatchObject({
      sheetId: "t",
      selection: { row: 1, column: 0 },
    });
    expect(save).not.toHaveBeenCalled();
  } finally {
    ui.close();
    session.presenter.dispose();
  }
});
