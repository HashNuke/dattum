import { afterEach, expect, it, vi } from "vitest";
import { createWorkbook } from "@dattum/core";
import type { XlsxImport } from "@dattum/xlsx";
import * as local from "./local-xlsx";
import { createWorkspace, type Workspace } from "./workspace";

function gate<T>() {
  let resolve!: (value: T) => void, reject!: (reason: Error) => void;
  const result = new Promise<T>((yes, no) => {
    resolve = yes;
    reject = no;
  });
  return { result, resolve, reject };
}
const turn = () => new Promise<void>((done) => setTimeout(done, 0));
const file = (name = "stock.xlsx") => new File(["stock"], name);
function fixture() {
  const product: XlsxImport = {
    dialect: "transitional",
    edition: "unknown",
    declaration: "undeclared",
    observedParts: [],
    warnings: [],
    blocked: [],
    decodeMs: 1,
    deliveryMs: 1,
    workbook: createWorkbook([
      {
        name: "Stock",
        id: "s",
        cells: [{ row: 1, column: 2, value: 17 }],
      },
    ]),
  };
  const decode = vi.fn<local.Codec["importXlsx"]>().mockResolvedValue(product);
  const codec = { importXlsx: decode, inputLimit: 10, exportXlsx: vi.fn() };
  const load = vi.fn(async () => codec);
  const store = createWorkspace(load);
  return { store, codec, load, product, decode };
}
afterEach(() => vi.restoreAllMocks());

const interrupt = {
  cancel: (store: Workspace) => store.cancelOpen(),
  supersede: (store: Workspace) => store.openXlsx(file("new.xlsx")),
  switch: (store: Workspace) => store.switchTo(0),
  close: (store: Workspace) => {
    const { active } = store.getSnapshot();
    store.close(active.id, active.presenter.getSnapshot());
  },
  new: (store: Workspace) => store.newBlank(),
  dispose: (store: Workspace) => store.dispose(),
};

for (const stage of ["load", "read", "decode", "adopt"] as const) {
  for (const late of ["success", "failure"] as const) {
    it.each(Object.keys(interrupt) as (keyof typeof interrupt)[])(
      `%s during ${stage} ignores a late ${late}`,
      async (action) => {
        const { store, load, codec, product, decode } = fixture();
        store.newBlank();
        const started = gate<void>(),
          delayed = gate<void>();
        const stale = file("old.xlsx");
        let incoming: local.ImportedSession | undefined;
        async function wait<T>(value: T) {
          started.resolve();
          await delayed.result;
          return value;
        }
        if (stage === "load") load.mockImplementationOnce(() => wait(codec));
        if (stage === "read")
          vi.spyOn(stale, "arrayBuffer").mockImplementation(() =>
            wait(new ArrayBuffer(3)),
          );
        if (stage === "decode")
          decode.mockImplementationOnce(() => wait(product));
        if (stage === "adopt") {
          const read = local.readLocalXlsx;
          vi.spyOn(local, "readLocalXlsx").mockImplementationOnce(
            async (...args) => {
              if (late === "failure")
                throw await wait(Error("Failed during setup"));
              incoming = await read(...args);
              vi.spyOn(incoming.presenter, "dispose");
              return wait(incoming);
            },
          );
        }
        const opening = store.openXlsx(stale);
        await started.result;
        await interrupt[action](store);
        const snapshot = store.getSnapshot();
        if (action === "supersede")
          expect(snapshot.active.name).toBe("new.xlsx");
        if (action === "cancel")
          expect(snapshot.notice?.kind).toBe("cancelled");
        if (stage !== "adopt") {
          // A cancelled caller must settle before the browser or a delayed
          // codec returns. Check the next task, without a wall-time threshold.
          const settled = vi.fn();
          void opening.then(settled);
          await turn();
          expect.soft(settled).toHaveBeenCalledOnce();
        }
        if (late === "failure") delayed.reject(Error("late"));
        else delayed.resolve();
        await opening;
        await turn();
        expect(store.getSnapshot()).toBe(snapshot);
        expect(snapshot.documents.some((d) => d.name === "old.xlsx")).toBe(
          false,
        );
        if (incoming) expect(incoming.presenter.dispose).toHaveBeenCalledOnce();
        if (stage === "load" || stage === "read")
          expect(decode).toHaveBeenCalledTimes(action === "supersede" ? 1 : 0);
        if (action !== "dispose") {
          await store.openXlsx(file("retry.xlsx"));
          expect(store.getSnapshot().active.name).toBe("retry.xlsx");
          store.dispose();
        }
      },
    );
  }
}

it.each(["cancel", "supersede", "switch", "close", "new"] as const)(
  "a request from an abort callback wins over %s",
  async (action) => {
    const { store, decode, product } = fixture();
    store.newBlank();
    const started = gate<void>(),
      release = gate<void>();
    let newest!: Promise<void>;
    decode.mockImplementationOnce(async (_bytes, options) => {
      options!.signal!.addEventListener("abort", () => {
        newest = store.openXlsx(file("last.xlsx"));
      });
      started.resolve();
      await release.result;
      return product;
    });
    const first = store.openXlsx(file());
    await started.result;
    await interrupt[action](store);
    expect(store.getSnapshot().notice?.kind).not.toBe("cancelled");
    release.resolve();
    await Promise.all([first, newest]);
    expect(store.getSnapshot().active.name).toBe("last.xlsx");
    expect(store.getSnapshot().documents.map((d) => d.name)).toEqual([
      "Sales workbook",
      "Book 1",
      "last.xlsx",
    ]);
    store.dispose();
  },
);

it("disposes an unclaimed session if change tracking fails to initialize", async () => {
  const { store } = fixture();
  const read = local.readLocalXlsx;
  let incoming!: local.ImportedSession;
  vi.spyOn(local, "readLocalXlsx").mockImplementationOnce(async (...args) => {
    incoming = await read(...args);
    return {
      ...incoming,
      source: {
        ...incoming.source,
        getWorkbook() {
          throw Error("setup");
        },
      },
    };
  });
  const before = store.getSnapshot();
  await store.openXlsx(file());
  expect(incoming.presenter.isDisposed()).toBe(true);
  expect(store.getSnapshot().documents).toBe(before.documents);
  expect(store.getSnapshot().notice?.kind).toBe("error");
  await store.openXlsx(file("retry.xlsx"));
  expect(store.getSnapshot().active.name).toBe("retry.xlsx");
  store.dispose();
});

it.each(["typing", "commit", "move"])(
  "keeps the active book if %s invalidates close during abort",
  async (action) => {
    const { store, decode, product } = fixture();
    store.newBlank();
    const { active } = store.getSnapshot(),
      p = active.presenter;
    const before = p.getSnapshot(),
      started = gate<void>(),
      release = gate<void>();
    decode.mockImplementationOnce(async (_bytes, options) => {
      options!.signal!.addEventListener("abort", () => {
        if (action === "move") p.select({ row: 1, column: 2 });
        else {
          p.draft("new unsaved");
          if (action === "commit") p.commit();
        }
      });
      started.resolve();
      await release.result;
      return product;
    });
    const first = store.openXlsx(file());
    await started.result;
    try {
      expect(() => store.close(active.id, before)).toThrow("Workbook changed");
      expect(store.getSnapshot().active).toBe(active);
      expect(store.getSnapshot().notice?.kind).toBe("cancelled");
      expect(p.isDisposed()).toBe(false);
      if (action === "move")
        expect(p.getSnapshot().selection).toEqual({ row: 1, column: 2 });
      else expect(p.getSnapshot().draft).toBe("new unsaved");
    } finally {
      release.resolve();
      await first;
      store.dispose();
    }
  },
);

it.each([
  ["load", "XLSX support"],
  ["read", "local file"],
  ["size", "32 MiB"],
  ["invalid", "XLSX"],
  ["conflict", "conflicting"],
  ["unsupported", "support"],
  ["protected", "unprotected"],
  ["corrupt", "Could not read this XLSX file"],
  ["limit", "local import limits"],
  ["timeout", "timed out"],
  ["worker", "worker"],
  ["open", "another XLSX file"],
  ["cancel", "cancelled"],
] as const)(
  "preserves the source edit, history and original bytes on %s and accepts the next file",
  async (code, guidance) => {
    const { store, decode, load } = fixture();
    await store.openXlsx(file());
    const { active, documents } = store.getSnapshot();
    if (active.origin !== "imported") throw Error("Stock was not opened");
    const p = active.presenter;
    p.select({ row: 1, column: 2 });
    for (const value of ["22", "31"]) {
      p.draft(value);
      expect(p.commit()).toBe(true);
    }
    p.undo();
    expect(p.getSnapshot()).toMatchObject({
      draft: "22",
      canUndo: true,
      canRedo: true,
    });
    active.session.scroll.set("s", [128, 232]);
    const original = active.session.original.slice(0);
    const started = gate<void>(),
      release = gate<void>();
    const input =
      code === "size"
        ? new File(["oversized test data"], "retry.xlsx")
        : file("retry.xlsx");
    const internal = Error("private filename or decoder detail");
    if (code === "load") load.mockRejectedValueOnce(internal);
    else if (code === "read")
      vi.spyOn(input, "arrayBuffer").mockRejectedValue(internal);
    else if (code === "cancel")
      decode.mockImplementationOnce(async () => {
        started.resolve();
        await release.result;
        throw internal;
      });
    else if (code !== "size")
      decode.mockRejectedValueOnce(
        Object.assign(internal, {
          code: code === "open" ? "constructor" : code,
        }),
      );
    const attempt = store.openXlsx(input);
    p.draft("Unfinished");
    const selection = p.getSnapshot(),
      changes = active.changes.getSnapshot();
    expect(changes.count).toBe(1);
    if (code === "cancel") {
      await started.result;
      store.cancelOpen();
      release.resolve();
    }
    await attempt;
    const state = store.getSnapshot();
    expect(state.notice?.message).toContain(guidance);
    expect(state.notice?.message).not.toContain(internal.message);
    if (code === "cancel") expect(state.notice?.kind).toBe("cancelled");
    else expect(state.notice).toMatchObject({ kind: "error", code });
    expect(state.documents).toBe(documents);
    expect(state.active).toBe(active);
    expect(p.getSnapshot()).toBe(selection);
    expect(active.changes.getSnapshot()).toBe(changes);
    expect(active.session.scroll.get("s")).toEqual([128, 232]);
    expect(new Uint8Array(active.session.original)).toEqual(
      new Uint8Array(original),
    );
    p.cancel();
    p.redo();
    expect(p.getSnapshot().draft).toBe("31");
    p.undo();
    expect(p.getSnapshot().draft).toBe("22");
    p.undo();
    expect(p.getSnapshot().draft).toBe("17");
    await store.openXlsx(file("retry.xlsx"));
    expect(store.getSnapshot().active.name).toBe("retry.xlsx");
    expect(store.getSnapshot().notice).toBeUndefined();
    expect(new Uint8Array(active.session.original)).toEqual(
      new Uint8Array(original),
    );
    store.dispose();
  },
);

it("keeps actionable guidance for a known format disagreement without echoing other details", () => {
  const hint = "Workbook conformance disagrees with its dialect";
  const issue = (message: string) =>
    local.fileProblem(Object.assign(Error(message), { code: "conflict" }));
  expect(issue(hint)).toMatchObject({
    code: "conflict",
    message: expect.stringContaining("Strict or Transitional"),
  });
  expect(issue(hint + " at a customer filename").message).not.toContain(
    "customer",
  );
});

it.each(["code", "message"])(
  "does not execute a codec's %s accessor while reporting a failure",
  async (field) => {
    const { store, decode } = fixture();
    store.newBlank();
    const { active } = store.getSnapshot();
    const read = vi.fn(() => {
      store.close(active.id, active.presenter.getSnapshot());
      throw Error("error detail unavailable");
    });
    const problem = Object.assign(Error("decoder"), { code: "conflict" });
    decode.mockRejectedValueOnce(
      Object.defineProperty(problem, field, { get: read }),
    );
    await store.openXlsx(file());
    expect(read).not.toHaveBeenCalled();
    expect(store.getSnapshot().active).toBe(active);
    expect(active.presenter.isDisposed()).toBe(false);
    expect(store.getSnapshot().notice).toMatchObject({
      kind: "error",
      code: field === "code" ? "open" : "conflict",
    });
    store.dispose();
  },
);

it("keeps a document switch made during error translation and observes unreadable diagnostics", async () => {
  const { store, decode } = fixture();
  store.newBlank();
  const { active } = store.getSnapshot();
  const problem = new Proxy(Error("decoder"), {
    getOwnPropertyDescriptor() {
      store.close(active.id, active.presenter.getSnapshot());
      throw Error("diagnostic unavailable");
    },
  });
  decode.mockRejectedValueOnce(problem);
  await store.openXlsx(file());
  expect(store.getSnapshot().active.id).toBe(0);
  expect(store.getSnapshot().notice).toBeUndefined();
  expect(active.presenter.isDisposed()).toBe(true);
  await store.openXlsx(file());
  expect(store.getSnapshot().active.origin).toBe("imported");
  store.dispose();
});
