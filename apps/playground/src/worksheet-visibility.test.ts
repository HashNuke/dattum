import { originalRangeReview } from "./worksheet-range-review";
import { readFileSync } from "node:fs";
import { afterEach, expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  sheetVisibilityCommands,
  visibleSheets,
} from "@dattum/core";
import * as xlsx from "@dattum/xlsx";
import { decodeXlsx } from "../../../packages/xlsx/src/import";
import { createWorkspace } from "./workspace";
import {
  hiddenCopyRisk,
  originalHiddenCount,
  readLocalXlsx,
  type Codec,
} from "./local-xlsx";

afterEach(() => vi.unstubAllGlobals());

async function fromFile(name = "hidden-calc") {
  const bytes = new Uint8Array(
    readFileSync(
      new URL(
        "../../../packages/xlsx/fixtures/" + name + ".xlsx",
        import.meta.url,
      ),
    ),
  );
  const result = {
    ...(await decodeXlsx(bytes, true)),
    decodeMs: 0,
    deliveryMs: 1,
  };
  vi.stubGlobal(
    "Worker",
    class {
      onmessage!: (e: { data: unknown }) => void;
      terminate() {}
      postMessage() {
        this.onmessage({
          data: {
            sentAt: performance.timeOrigin + performance.now(),
            result: structuredClone(result),
          },
        });
      }
    },
  );
  const file = {
    name: "book.xlsx",
    size: bytes.length,
    arrayBuffer: async () => bytes.slice().buffer,
  } as File;
  const read = (codec: Codec) =>
    readLocalXlsx(file, codec, new AbortController().signal, () => {});
  return { result, read, file };
}

it("gives the starter and each new authored book its own actions and uses the ordinary history", () => {
  const workspace = createWorkspace();
  try {
    const first = workspace.getSnapshot().active;
    if (first.origin !== "authored") throw Error("Expected starter");
    first.visibility.hide(0, "sales");
    expect(first.presenter.getSnapshot().sheetId).toBe("inventory");
    expect(first.changes.getSnapshot()).toMatchObject({
      dirty: true,
      visibility: true,
    });
    workspace.newBlank();
    const next = workspace.getSnapshot().active;
    if (next.origin !== "authored") throw Error("Expected blank");
    expect(next.visibility.getSnapshot()).toMatchObject({
      canHide: false,
      canShow: false,
    });
    next.sheets.add(0);
    next.visibility.hide(1, "first");
    expect(next.visibility.listHidden()).toEqual([
      { id: "first", label: "Sheet 1" },
    ]);
    expect(first.visibility.listHidden()).toEqual([
      { id: "sales", label: "Sales" },
    ]);
    next.presenter.undo();
    expect(next.visibility.listHidden()).toEqual([]);
  } finally {
    workspace.dispose();
  }
});

it.each(["hidden-links-strict", "hidden-links-transitional", "hidden-calc"])(
  "restores Rates only through the verified client in %s and preserves the exact original",
  async (name) => {
    const { read, file } = await fromFile(name);
    const session = await read(xlsx);
    try {
      const { visibility, presenter, source } = session;
      if (!visibility) throw Error("No restoration grant");
      expect(visibility).not.toHaveProperty("hide");
      const before = presenter.getSnapshot(),
        original = originalHiddenCount(session.workbook);
      const commands = sheetVisibilityCommands(
        visibility,
        presenter,
        (search) => search("Rates").matches[0].id,
      );
      expect(commands).not.toHaveProperty("hide");
      await commands.show.run({ presenter, snapshot: before, origin: "bar" });
      expect(visibleSheets(source.getWorkbook())).toHaveLength(3);
      expect(presenter.getSnapshot()).toMatchObject({
        revision: 1,
        canEditFormulas: false,
        canEditCells: false,
        sheetId: before.sheetId,
      });
      expect(originalHiddenCount(session.workbook)).toBe(original);
      expect(hiddenCopyRisk(session, source.getWorkbook())).toBe(true);
      expect(session.original).toEqual(await file.arrayBuffer());
      presenter.undo();
      expect(visibleSheets(source.getWorkbook())).toHaveLength(2);
    } finally {
      session.presenter.dispose();
    }
  },
);

it("does not accept injected capabilities or an unrelated earlier result from a custom loader", async () => {
  const { read, file, result } = await fromFile();
  const earlier = await xlsx.importXlsx(await file.arrayBuffer(), {
    includeHiddenSheets: true,
  });
  const fake = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ id: "a", name: "Sales" }]),
    visibility: true,
  });
  for (const input of [earlier, { ...result, visibility: fake.visibility }]) {
    const session = await read({ ...xlsx, importXlsx: async () => input });
    try {
      expect(session.visibility).toBeUndefined();
    } finally {
      session.presenter.dispose();
    }
  }
  expect(
    xlsx.createRestorableXlsx(earlier).visibility.getSnapshot().canShow,
  ).toBe(true);
});

it("never reads an extra visibility accessor while projecting a third-party document", async () => {
  const { read, file, result } = await fromFile();
  const earlier = await xlsx.importXlsx(await file.arrayBuffer(), {
    includeHiddenSheets: true,
  });
  const visibility = vi.fn(() => xlsx.createRestorableXlsx(earlier).visibility);
  const session = await read({
    ...xlsx,
    importXlsx: async () => ({
      ...result,
      get visibility() {
        return visibility();
      },
    }),
  });
  try {
    expect(visibility).not.toHaveBeenCalled();
    expect(session.visibility).toBeUndefined();
    expect(
      xlsx.createRestorableXlsx(earlier).visibility.getSnapshot().canShow,
    ).toBe(true);
  } finally {
    session.presenter.dispose();
  }
});

it("limits original range navigation to the visible sheet before Show and after Undo", async () => {
  const { read, result } = await fromFile("hidden-strict");
  const hidden = result.workbook.sheets[0];
  result.sheetDimensions = Object.freeze(
    result.sheetDimensions.map((report) =>
      report.sheetId === hidden.id
        ? {
            ...report,
            declaration: { status: "valid" as const, ref: "A1" },
            outside: { address: "B2", kind: "content" as const },
          }
        : report,
    ),
  );
  const session = await read(xlsx);
  const { presenter: p, visibility } = session;
  try {
    expect(originalRangeReview(session)?.name).toBe("Catalog");
    expect(originalRangeReview(session)?.target).toBeUndefined();
    visibility!.show(0, hidden.id);
    p.activate(hidden.id);
    const shown = p.getSnapshot();
    const before = session.workbook;
    expect(
      originalRangeReview(
        {
          ...session,
          source: { ...session.source, getWorkbook: () => before },
        },
        shown,
      ),
    ).toBeUndefined();
    const review = originalRangeReview(session);
    expect(review).toMatchObject({ name: "Rates", target: "B2" });
    expect(review?.goTo).toBeDefined();
    p.undo();
    expect(originalRangeReview(session, shown)).toBeUndefined();
    expect(originalRangeReview(session)?.name).not.toBe("Rates");
    expect(review?.goTo?.(session)).toBe(false);
    expect(originalRangeReview(session)?.target).toBeUndefined();
  } finally {
    p.dispose();
  }
});
