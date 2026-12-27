import { afterEach, expect, it, vi } from "vitest";
import { createWorkbook } from "@dattam/core";
import type { XlsxImport } from "@dattam/xlsx";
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
