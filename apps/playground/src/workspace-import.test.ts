import { expect, it, vi } from "vitest";
import { createWorkbook } from "@dattum/core";
import { createWorkspace } from "./workspace";

function future<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}
function sample(name = "Stock") {
  return {
    dialect: "transitional",
    declaration: "undeclared",
    edition: "unknown",
    observedParts: [],
    workbook: createWorkbook([
      {
        name,
        id: "s",
        cells: [
          { row: 0, column: 0, value: 17 },
          { row: 0, column: 1, value: { formula: "A1*2", cached: 34 } },
        ],
      },
    ]),
    blocked: ["drawing"],
    warnings: ["No charts"],
    decodeMs: 1,
    deliveryMs: 1,
  };
}
function fixture() {
  const codec = {
    importXlsx: vi.fn().mockResolvedValue(sample()),
    inputLimit: 10,
    exportXlsx: vi.fn(),
  };
  const store = createWorkspace(async () => codec);
  return { store, codec };
}
const file = (name = "stock.xlsx") =>
  new File([new Uint8Array([5, 4, 3])], name);

it("opens a separate import with exact original bytes, loss report, typed values and protected formulas", async () => {
  const { store, codec } = fixture(),
    starter = store.getSnapshot().active;
  starter.presenter.draft("4");
  starter.presenter.commit();
  await store.openXlsx(file());
  expect(codec.importXlsx).toHaveBeenCalledWith(
    expect.any(ArrayBuffer),
    expect.objectContaining({
      includeHiddenSheets: true,
      signal: expect.any(AbortSignal),
    }),
  );
  const { active, documents } = store.getSnapshot();
  expect(documents).toHaveLength(2);
  if (active.origin !== "imported") throw Error("Expected an import");
  expect(active.name).toBe("stock.xlsx");
  expect(active.session.blocked).toEqual(["drawing"]);
  expect(active.session.warnings).toEqual(["No charts"]);
  expect(new Uint8Array(active.session.original)).toEqual(
    new Uint8Array([5, 4, 3]),
  );
  expect(active.session.write).toBe(codec.exportXlsx);
  expect(active.session.presenter).toBe(active.presenter);
  const p = active.presenter;
  expect(p.getSnapshot()).toMatchObject({
    canEditCells: false,
    canEditFormulas: false,
    canUndo: false,
  });
  p.select({ row: 0, column: 1 });
  expect(p.getSnapshot().readOnly).toBe(true);
  p.select({ row: 0, column: 0 });
  p.draft("oops");
  expect(p.commit()).toBe(false);
  p.draft("21");
  expect(p.commit()).toBe(true);
  store.switchTo(0);
  expect(starter.presenter.project(10, 6).rows[9].cells[4].text).toBe("$99.00");
  store.switchTo(active.id);
  expect(store.getSnapshot().active).toBe(active);
  expect(p.getSnapshot().draft).toBe("21");
  p.undo();
  expect(p.getSnapshot().draft).toBe("17");
  store.close(active.id, p.getSnapshot());
  expect(p.isDisposed()).toBe(true);
  expect(store.getSnapshot().documents).toEqual([starter]);
  expect(codec.exportXlsx).not.toHaveBeenCalled();
  store.dispose();
});

it("checks file size before reading and preserves state across a failed open and retry", async () => {
  const { store, codec } = fixture(),
    before = store.getSnapshot();
  const big = new File(["x".repeat(12)], "too-big.xlsx");
  const read = vi.spyOn(big, "arrayBuffer");
  await store.openXlsx(big);
  expect(read).not.toHaveBeenCalled();
  expect(store.getSnapshot().notice?.kind).toBe("error");
  expect(store.getSnapshot().active).toBe(before.active);
  codec.importXlsx.mockRejectedValueOnce(Error("Invalid worksheet"));
  await store.openXlsx(file());
  expect(store.getSnapshot().notice).toMatchObject({
    kind: "error",
    code: "open",
    message: "Could not open this workbook. Try another XLSX file.",
  });
  expect(store.getSnapshot().documents).toEqual(before.documents);
  await store.openXlsx(file());
  expect(store.getSnapshot().active.origin).toBe("imported");
  expect(store.getSnapshot().notice).toBeUndefined();
  store.dispose();
});

it("cancels a pending byte read and never sends cancelled input to a worker", async () => {
  const { store, codec } = fixture();
  const reading = future<ArrayBuffer>(),
    input = file();
  const read = vi.spyOn(input, "arrayBuffer").mockReturnValue(reading.promise);
  const job = store.openXlsx(input);
  await vi.waitFor(() => expect(read).toHaveBeenCalled());
  store.cancelOpen();
  reading.resolve(new ArrayBuffer(3));
  await job;
  expect(codec.importXlsx).not.toHaveBeenCalled();
  expect(store.getSnapshot().notice?.kind).toBe("cancelled");
  store.dismissNotice();
  expect(store.getSnapshot().notice).toBeUndefined();
  store.dispose();
});

it.each(["new", "close", "switch", "dispose", "supersede"])(
  "ignores an obsolete worker reply after %s",
  async (action) => {
    const { store, codec } = fixture();
    store.newBlank();
    const slow = future<ReturnType<typeof sample>>();
    codec.importXlsx.mockReturnValueOnce(slow.promise);
    const job = store.openXlsx(file("obsolete.xlsx"));
    await vi.waitFor(() => expect(codec.importXlsx).toHaveBeenCalledOnce());
    const { active } = store.getSnapshot();
    if (action === "new") store.newBlank();
    if (action === "switch") store.switchTo(0);
    if (action === "close")
      store.close(active.id, active.presenter.getSnapshot());
    if (action === "dispose") store.dispose();
    if (action === "supersede") await store.openXlsx(file("latest.xlsx"));
    expect(codec.importXlsx.mock.calls[0][1].signal.aborted).toBe(true);
    const current = store.getSnapshot();
    slow.resolve(sample("Slow"));
    await job;
    expect(store.getSnapshot()).toBe(current);
    expect(current.documents.some((doc) => doc.name === "obsolete.xlsx")).toBe(
      false,
    );
    if (action === "supersede") expect(current.active.name).toBe("latest.xlsx");
    store.dispose();
  },
);

it.each(["edit", "review", "select"])(
  "finishes a local import while the source enters %s",
  async (mode) => {
    const { store, codec } = fixture(),
      { active } = store.getSnapshot();
    const slow = future<ReturnType<typeof sample>>();
    codec.importXlsx.mockReturnValueOnce(slow.promise);
    const job = store.openXlsx(file());
    await vi.waitFor(() => expect(codec.importXlsx).toHaveBeenCalledOnce());
    if (mode === "edit") active.presenter.draft("partial");
    if (mode === "review")
      expect(active.presenter.previewPaste("5")).toBe(true);
    if (mode === "select") active.presenter.select({ row: 2, column: 3 });
    const snapshot = active.presenter.getSnapshot();
    slow.resolve(sample());
    await job;
    const after = store.getSnapshot(),
      doc = after.documents[1];
    expect(doc.origin).toBe("imported");
    expect(active.presenter.getSnapshot()).toBe(snapshot);
    if (mode === "select") expect(after.active).toBe(doc);
    else {
      expect(after.active).toBe(active);
      expect(after.notice).toMatchObject({ kind: "ready", id: doc.id });
      store.switchTo(doc.id);
      expect(store.getSnapshot().active).toBe(doc);
      expect(store.getSnapshot().notice).toBeUndefined();
    }
    store.dispose();
  },
);

it("gives two files with the same name independent views and ownership", async () => {
  const { store } = fixture();
  await store.openXlsx(file());
  const first = store.getSnapshot().active;
  if (first.origin !== "imported") throw Error("Expected import");
  first.session.scroll.set("s", [125, 233]);
  await store.openXlsx(file());
  const second = store.getSnapshot().active;
  if (second.origin !== "imported") throw Error("Expected import");
  expect(second.name).not.toEqual(first.name);
  expect(second.session.scroll.size).toBe(0);
  expect(first.session.scroll.get("s")).toEqual([125, 233]);
  store.close(second.id, second.presenter.getSnapshot());
  expect(first.presenter.isDisposed()).toBe(false);
  store.dispose();
  expect(first.presenter.isDisposed()).toBe(true);
});
it("removes retained original bytes from the last workspace snapshot on disposal", async () => {
  const { store } = fixture();
  await store.openXlsx(file());
  const doc = store.getSnapshot().active;
  const handler = vi.fn();
  store.subscribe(handler);
  store.dispose();
  expect(handler).not.toHaveBeenCalled();
  expect(doc.presenter.isDisposed()).toBe(true);
  expect(store.getSnapshot().active).not.toBe(doc);
  expect(store.getSnapshot().documents).not.toContain(doc);
});
it("avoids a new blank workbook name colliding with an imported filename", async () => {
  const { store } = fixture();
  await store.openXlsx(file("Book 2"));
  store.newBlank();
  const names = store.getSnapshot().documents.map((d) => d.name);
  expect(new Set(names).size).toBe(names.length);
  store.dispose();
});
it("clears busy state if a host observer interrupts an open and allows retry", async () => {
  const { store } = fixture();
  const stop = store.subscribe(() => {
    throw Error("broken host");
  });
  await expect(store.openXlsx(file())).rejects.toThrow("broken host");
  stop();
  expect(store.getSnapshot().notice?.kind).not.toBe("busy");
  await store.openXlsx(file());
  expect(store.getSnapshot().active.origin).toBe("imported");
  store.dispose();
});

it("defers automatic activation until the user can leave a secondary tool", async () => {
  const { store } = fixture();
  const source = store.getSnapshot().active;
  const release = store.holdActivation(source);
  await store.openXlsx(file());
  expect(store.getSnapshot().active).toBe(source);
  expect(store.getSnapshot().notice).toMatchObject({
    kind: "ready",
    held: true,
  });
  release();
  const next = store.getSnapshot();
  expect(next.active).toBe(source);
  expect(next.notice).toMatchObject({ kind: "ready", held: false });
  store.switchTo(next.documents[1].id);
  const releaseImport = store.holdActivation(next.documents[1]);
  store.switchTo(source.id);
  await store.openXlsx(file());
  expect(store.getSnapshot().active.name).toBe("stock.xlsx (2)");
  releaseImport();
  store.dispose();
});

it("rolls back a hold if notification fails before it can return a release", async () => {
  const { store } = fixture();
  const source = store.getSnapshot().active;
  source.presenter.draft("pending");
  await store.openXlsx(file());
  source.presenter.cancel();
  const stop = store.subscribe(() => {
    throw Error("broken host");
  });
  expect(() => store.holdActivation(source)).toThrow("broken host");
  stop();
  expect(store.getSnapshot().notice).toMatchObject({
    kind: "ready",
    held: false,
  });
  store.dismissNotice();
  await store.openXlsx(file("another.xlsx"));
  expect(store.getSnapshot().active.name).toBe("another.xlsx");
  store.dispose();
});

it("tracks values before the tool opens and keeps baselines private to each registration, even for duplicate files", async () => {
  const { store } = fixture();
  const sales = store.getSnapshot().active;
  sales.presenter.draft("4");
  sales.presenter.commit();
  sales.presenter.activate("inventory");
  sales.presenter.select({ row: 1, column: 2 });
  sales.presenter.draft("7");
  sales.presenter.commit();
  await store.openXlsx(file());
  const first = store.getSnapshot().active;
  first.presenter.draft("18");
  expect(first.presenter.commit()).toBe(true);
  await store.openXlsx(file());
  const second = store.getSnapshot().active;
  if (first.origin !== "imported") throw Error();
  expect("apply" in first.session.source).toBe(false);
  expect(first.changes.list("s")[0]).toMatchObject({
    previous: "17",
    current: "18",
  });
  first.changes.setMarked(true);
  expect(second.changes.getSnapshot()).toMatchObject({
    marked: false,
    dirty: false,
  });
  expect(sales.changes.getSnapshot()).toMatchObject({
    marked: false,
    count: 2,
  });
  expect(sales.changes.list("sales")[0]).toMatchObject({
    address: "C2",
    previous: "2",
    current: "4",
  });
  expect(sales.changes.list("inventory")[0]).toMatchObject({
    address: "C2",
    previous: "4",
    current: "7",
  });
  store.newBlank();
  const blank = store.getSnapshot().active;
  expect(blank.presenter.previewPaste("1\t2")).toBe(true);
  expect(blank.changes.getSnapshot().count).toBe(0);
  blank.presenter.confirmPaste();
  expect(blank.changes.getSnapshot().count).toBe(2);
  store.switchTo(first.id);
  expect(first.changes.getSnapshot()).toMatchObject({ count: 1, marked: true });
  store.close(first.id, first.presenter.getSnapshot());
  expect(first.changes.list("s")).toHaveLength(0);
  expect(() => first.changes.subscribe(() => {})).toThrow();
  store.dispose();
  for (const doc of [sales, blank, second])
    expect(() => doc.changes.subscribe(() => {})).toThrow();
});
