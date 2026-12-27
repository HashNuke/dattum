// @vitest-environment jsdom
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { expect, it, vi, afterEach } from "vitest";
import { createWorkbook } from "@dattum/core";
import { readLocalXlsx, type ImportedSession } from "./local-xlsx";
import { WorkbookSource } from "./WorkbookSource";

const sessions: ImportedSession[] = [];
async function setup() {
  const book = createWorkbook([
    {
      name: "Catalog",
      id: "a",
      cells: [{ row: 8, column: 5, value: "Water" }],
    },
    { name: "Orders", id: "b" },
    { name: "Internal", id: "private", visibility: "veryHidden" },
  ]);
  const file = {
    name: "Book.xlsx",
    size: 1,
    arrayBuffer: async () => new ArrayBuffer(1),
  } as File;
  const session = await readLocalXlsx(
    file,
    {
      inputLimit: 1,
      exportXlsx: vi.fn(),
      importXlsx: async () => ({
        workbook: book,
        dialect: "strict",
        declaration: "strict",
        edition: "unknown",
        warnings: [],
        blocked: [],
        observedParts: [],
        decodeMs: 0,
        deliveryMs: 1,
        sheetDimensions: [
          {
            sheetId: "a",
            declaration: { status: "valid", ref: "A1" },
            cellRecords: "A1:F9",
            outside: { address: "F9", kind: "content" },
          },
          {
            sheetId: "b",
            declaration: { status: "absent" },
            cellRecords: null,
          },
          {
            sheetId: "private",
            declaration: { status: "valid", ref: "AC412" },
            cellRecords: "ZZ940",
            outside: { address: "ZZ940", kind: "content" },
          },
        ],
      }),
    },
    new AbortController().signal,
    () => {},
  );
  sessions.push(session);
  return session;
}

const dispose: (() => void)[] = [];
afterEach(() => {
  for (const clean of dispose.splice(0)) clean();
  for (const session of sessions.splice(0)) session.presenter.dispose();
});

async function panel() {
  const session = await setup();
  const host = document.createElement("section");
  document.body.append(host);
  const root = createRoot(host);
  const onLocate = vi.fn();
  const show = (next: ImportedSession) =>
    flushSync(() =>
      root.render(<WorkbookSource session={next} onLocate={onLocate} />),
    );
  show(session);
  dispose.push(() => {
    root.unmount();
    host.remove();
  });
  const action = () =>
    Array.from(host.querySelectorAll("button")).find(
      (b) => b.textContent === "Go to F9",
    );
  return { host, action, onLocate, show, session, p: session.presenter };
}

it("shows only the active report and completes a focus handoff on a successful jump", async () => {
  const { host, action, onLocate, p } = await panel();
  expect(host.textContent).toContain("Original range · Catalog");
  expect(host.textContent).toContain("A1:F9");
  expect(host.innerHTML).not.toMatch(/Internal|AC412|ZZ940/);
  flushSync(() => action()!.click());
  expect(p.getSnapshot().selection).toEqual({ row: 8, column: 5 });
  expect(onLocate).toHaveBeenCalledOnce();
  flushSync(() => p.activate("b"));
  expect(host.textContent).toContain("Original range · Orders");
  expect(host.textContent).toContain("Not saved");
  expect(host.textContent).toContain("None");
  expect(host.innerHTML).not.toMatch(/Internal|AC412|ZZ940|F9/);
});

it("keeps the original report after edits and removes the jump during drafts and pastes", async () => {
  const { p, action, host } = await panel();
  expect(action()).toBeDefined();
  flushSync(() => p.draft("new"));
  expect(action()).toBeUndefined();
  flushSync(() => p.cancel());
  expect(action()).toBeDefined();
  flushSync(() => p.previewPaste("2"));
  expect(action()).toBeUndefined();
  flushSync(() => p.cancel());
  flushSync(() => {
    p.draft("new");
    p.commit();
  });
  expect(action()).toBeUndefined();
  expect(host.textContent).toContain("A1:F9");
});

it("does not restore focus after a superseding tab change", async () => {
  const { p, action, onLocate } = await panel();
  const stop = p.subscribe(() => {
    stop();
    p.activate("b");
  });
  flushSync(() => action()!.click());
  expect(p.getSnapshot().sheetId).toBe("b");
  expect(onLocate).not.toHaveBeenCalled();
});

it("withdraws a stale button on replacement and omits the section for a legacy adapter", async () => {
  const { action, show, session, host, onLocate } = await panel();
  const first = action()!;
  expect(first).toBeDefined();
  const next = await setup();
  show(next);
  first.click();
  expect(onLocate).not.toHaveBeenCalled();
  expect(
    [session, next].map((x) => x.presenter.getSnapshot().selection.row),
  ).toEqual([0, 0]);
  const { sheetDimensions, ...legacy } = next;
  expect(sheetDimensions).toHaveLength(3);
  show(legacy);
  expect(host.textContent).not.toContain("Original range");
});
