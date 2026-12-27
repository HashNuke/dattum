import { readFileSync } from "node:fs";
import { expect, it, vi, afterEach } from "vitest";
import { decodeXlsx } from "../../../packages/xlsx/src/import";
import {
  dataOnlyPlan,
  readLocalXlsx,
  type ImportedSession,
} from "./local-xlsx";
import { originalRangeReview } from "./worksheet-range-review";

const sessions: ImportedSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0))
    if (!session.presenter.isDisposed()) session.presenter.dispose();
});

async function open(name = "dimensions-strict") {
  const data = new Uint8Array(
    readFileSync(
      new URL(
        "../../../packages/xlsx/fixtures/" + name + ".xlsx",
        import.meta.url,
      ),
    ),
  );
  const value = {
    ...(await decodeXlsx(data, true)),
    decodeMs: 1,
    deliveryMs: 1,
  };
  const file = {
    name: "Input.xlsx",
    size: data.byteLength,
    arrayBuffer: async () => data.buffer,
  } as File;
  const session = await readLocalXlsx(
    file,
    {
      inputLimit: data.byteLength,
      exportXlsx: vi.fn(),
      importXlsx: async () => value,
    },
    new AbortController().signal,
    () => {},
  );
  sessions.push(session);
  return session;
}

it("moves to the real outside cell on the active tab without creating a change", async () => {
  const session = await open();
  const p = session.presenter;
  const initial = p.getSnapshot();
  expect(session.sheetDimensions?.length).toBe(2);
  const model = originalRangeReview(session);
  expect(model).toMatchObject({
    name: "Catalog",
    initiallyOpen: true,
    saved: "A1",
    records: "A1:F9",
    target: "F9",
  });
  expect(model?.goTo?.(session)).toBe(true);
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "19",
    selection: { row: 8, column: 5 },
    canUndo: false,
    revision: 0,
  });
  expect(p.getSnapshot().book).toBe(initial.book);
  expect(session.source.getChangeRevision()).toBe(0);
  p.activate("74");
  const orders = originalRangeReview(session);
  expect(orders).toMatchObject({
    name: "Orders",
    saved: "A1:E3",
    records: "A1:E3",
  });
  expect(orders?.goTo).toBeUndefined();
  expect(orders?.target).toBeUndefined();
});

it.each([
  "replace",
  "tab",
  "selection",
  "draft",
  "draft cancelled",
  "paste",
  "undo",
  "dispose",
])("rejects stale range actions after %s", async (action) => {
  const session = await open(),
    p = session.presenter;
  const model = originalRangeReview(session);
  expect(model?.goTo).toBeDefined();
  if (action === "replace") {
    const next = await open();
    expect(model?.goTo?.(next)).toBe(false);
    expect(next.presenter.getSnapshot().selection).toEqual({
      row: 0,
      column: 0,
    });
    return;
  }
  if (action === "tab") {
    p.activate("74");
    p.activate("19");
  }
  if (action === "selection") p.select({ row: 2, column: 3 });
  if (action === "draft" || action === "draft cancelled" || action === "undo") {
    p.draft("new");
    expect(originalRangeReview(session)?.goTo).toBeUndefined();
    if (action === "draft cancelled") p.cancel();
    if (action === "undo") {
      expect(p.commit()).toBe(true);
      expect(originalRangeReview(session)).toMatchObject({
        saved: "A1",
        records: "A1:F9",
      });
      expect(originalRangeReview(session)?.goTo).toBeUndefined();
      p.undo();
      expect(originalRangeReview(session)?.goTo).toBeUndefined();
    }
  }
  if (action === "paste") {
    expect(p.previewPaste("42")).toBe(true);
    expect(originalRangeReview(session)?.goTo).toBeUndefined();
  }
  if (action === "dispose") {
    p.dispose();
    expect(model?.goTo?.(session)).toBe(false);
    return;
  }
  const snapshot = p.getSnapshot();
  expect(model?.goTo?.(session)).toBe(false);
  expect(p.getSnapshot()).toBe(snapshot);
});

it("does not ask the view to focus a superseded jump", async () => {
  const session = await open(),
    p = session.presenter;
  const model = originalRangeReview(session);
  const stop = p.subscribe(() => {
    stop();
    p.activate("74");
  });
  expect(model?.goTo?.(session)).toBe(false);
  expect(p.getSnapshot().sheetId).toBe("74");
});

it("distinguishes no adapter report, no declaration and no stored cells", async () => {
  const session = await open("opening-strict");
  expect(
    originalRangeReview({ ...session, sheetDimensions: undefined }),
  ).toBeUndefined();
  expect(originalRangeReview(session)).toMatchObject({
    name: "Catalog",
    saved: "Not saved",
    records: "A1:D3",
  });
  const empty = await open("typed-calc");
  empty.presenter.activate(empty.workbook.sheets[1].id);
  const summary = originalRangeReview(empty);
  expect(summary).toMatchObject({ saved: "A1", records: "None" });
  expect(summary?.goTo).toBeUndefined();
});

it("presents a larger declaration neutrally and distinguishes invalid declarations", async () => {
  const session = await open(),
    [a, b] = session.sheetDimensions!;
  const review = (declaration: typeof b.declaration) =>
    originalRangeReview({
      ...session,
      sheetDimensions: [
        a,
        { sheetId: b.sheetId, declaration, cellRecords: "A1:F9" },
      ],
    });
  const large = review({ status: "valid", ref: "A1:G20" });
  expect(large?.detail).toMatch(/formatting/i);
  expect(large?.goTo).toBeUndefined();
  expect(large?.initiallyOpen).toBe(false);
  for (const reason of ["malformed", "duplicate", "misplaced"] as const) {
    const summary = review({ status: "invalid", reason });
    expect(summary?.saved).toBe("Invalid");
    expect(summary?.initiallyOpen).toBe(true);
    expect(summary?.detail).toBeTruthy();
    expect(summary?.goTo).toBeUndefined();
  }
});

it("checks hidden and blocked sources before inspecting ranges for a fresh file", async () => {
  const get = vi.fn(() => {
    throw Error("Read a blocked source report");
  });
  const hidden = await open("hidden-strict");
  const visible = await open();
  for (const session of [hidden, { ...visible, blocked: ["unavailable"] }]) {
    const guarded = Object.defineProperty({ ...session }, "sheetDimensions", {
      get,
    });
    expect(dataOnlyPlan(guarded, session.source.getWorkbook())).toMatchObject({
      blocked: true,
      includeSheetDimensions: false,
    });
  }
  expect(get).not.toHaveBeenCalled();
});
