import { expect, it, vi } from "vitest";
import {
  createFeedback,
  type ConfirmationRequest,
  createWorksheetMenus,
  sheetCommand,
  sheetVisibilityCommands,
  parseAddress,
} from "@dattum/core";
import { createWorksheetToolbar } from "@dattum/dom";
import { createWorkspace } from "./workspace";
import { sheetMenus } from "./sheet-menus";
import { save } from "./save";
import { exportXlsx, reviewXlsxExport } from "./workbook-codec";

vi.mock("./save", () => ({ save: vi.fn() }));
vi.mock("./workbook-codec", () => ({
  exportXlsx: vi.fn(),
  reviewXlsxExport: vi.fn(),
}));

function fixture() {
  const desk = createWorkspace();
  const { active: doc, documents } = desk.getSnapshot();
  if (doc.origin !== "authored") throw Error("Expected Sales");
  const { presenter: p } = doc;
  const notify = vi.fn();
  const present = vi.fn((request: ConfirmationRequest<unknown>) =>
    request.answer("cancel"),
  );
  const feedback = createFeedback({ notify, present });
  const controller = new AbortController();
  const noop = () => {};
  const options = sheetMenus(
    controller.signal,
    createWorksheetToolbar(),
    desk,
    doc,
    documents,
    noop,
    feedback,
    sheetCommand(doc.sheets, p),
    noop,
    noop,
    noop,
    sheetVisibilityCommands(
      doc.visibility,
      p,
      (search) => search().matches[0]?.id,
    ),
  );
  const menus = createWorksheetMenus(p, {}, options);
  return {
    p,
    controller,
    editor: doc.editor,
    menus,
    notify,
    present,
    dispose() {
      menus.dispose();
      feedback.dispose();
      desk.dispose();
    },
  };
}

it.each(["transitional", "strict"])(
  "opens a new %s file on the tab chosen at download",
  async (dialect) => {
    const { p, menus, dispose } = fixture();
    vi.mocked(save).mockClear();
    const bytes = new ArrayBuffer(16);
    vi.mocked(exportXlsx).mockClear().mockResolvedValueOnce(bytes);
    try {
      p.activate("inventory");
      const { book } = p.getSnapshot();
      const strict = dialect === "strict";
      const pending = menus.run(
        strict ? "sheet:downloadStrict" : "sheet:download",
        "bar",
      );
      p.activate("sales");
      await pending;
      expect(exportXlsx).toHaveBeenCalledExactlyOnceWith(
        book,
        expect.objectContaining({
          mode: "formatted",
          source: "new",
          dialect,
          activeSheetId: "inventory",
        }),
      );
      expect(save).toHaveBeenCalledExactlyOnceWith(
        bytes,
        strict ? "Spreadsheet-strict.xlsx" : "Spreadsheet.xlsx",
      );
      expect(p.getSnapshot().sheetId).toBe("sales");
    } finally {
      dispose();
    }
  },
);

it.each(["remove", "remove and redo", "close", "abort"])(
  "drops a pending workbook download after %s",
  async (action) => {
    const { p, menus, controller, notify, dispose } = fixture();
    vi.mocked(save).mockClear();
    let finish!: () => void;
    vi.mocked(exportXlsx)
      .mockClear()
      .mockImplementationOnce(
        () =>
          new Promise((resolve) => {
            finish = () => resolve(new ArrayBuffer(16));
          }),
      );
    try {
      await menus.run("addSheet", "bar");
      const pending = menus.run("sheet:download", "bar");
      await vi.waitFor(() => expect(exportXlsx).toHaveBeenCalledOnce());
      if (action === "abort") controller.abort();
      else if (action === "close") menus.dispose();
      else {
        p.undo();
        if (action === "remove and redo") p.redo();
      }
      finish();
      await pending;
      expect(save).not.toHaveBeenCalled();
      if (action.startsWith("remove"))
        expect(notify).toHaveBeenCalledExactlyOnceWith({
          severity: "warning",
          summary: expect.stringMatching(/Workbook changed/),
        });
      else expect(notify).not.toHaveBeenCalled();
    } finally {
      dispose();
    }
  },
);

it.each(["bar", "ribbon"] as const)(
  "sends one AutoSum warning from the %s to the workbook notice",
  async (origin) => {
    const { p, menus, notify, dispose } = fixture();
    try {
      p.select(parseAddress("C2"));
      const before = p.getSnapshot();
      await menus.run("autoSum", origin);
      expect(notify).toHaveBeenCalledTimes(1);
      expect(notify).toHaveBeenCalledWith({
        severity: "warning",
        summary: expect.stringMatching(/C2.*empty/i),
      });
      expect(p.getSnapshot()).toBe(before);
    } finally {
      dispose();
    }
  },
);

it("shows a real write failure as an error and recovers on a subsequent command", async () => {
  const { p, editor, menus, notify, dispose } = fixture();
  try {
    p.select(parseAddress("C10"));
    const stop = editor.registerValidator(() => {
      throw Error("This cell is protected.");
    });
    await menus.run("autoSum", "ribbon");
    expect(notify).toHaveBeenCalledExactlyOnceWith({
      severity: "error",
      summary: "This cell is protected.",
    });
    expect(editor.getChangeRevision()).toBe(0);
    stop();
    await menus.run("autoSum", "bar");
    expect(editor.getChangeRevision()).toBe(1);
    expect(notify).toHaveBeenCalledTimes(1);
  } finally {
    dispose();
  }
});

it("treats a nonstandard severity or a getter on an exception as an error", async () => {
  const { p, editor, menus, notify, dispose } = fixture();
  try {
    p.select(parseAddress("C10"));
    for (const severity of [
      { value: "hint" },
      {
        get() {
          throw Error("unreadable");
        },
      },
    ]) {
      const stop = editor.registerValidator(() => {
        throw Object.defineProperty(
          Error("Validation failed"),
          "severity",
          severity,
        );
      });
      await menus.run("autoSum", "bar");
      stop();
      expect(notify).toHaveBeenLastCalledWith({
        severity: "error",
        summary: "Validation failed",
      });
    }
    expect(notify).toHaveBeenCalledTimes(2);
  } finally {
    dispose();
  }
});

it("offers the same visibility commands in View and protects the last tab", async () => {
  const { p, menus, dispose } = fixture();
  try {
    const index = menus.bar.findIndex((group) => group.label === "View");
    const disabled = (id: string) =>
      menus.items("bar", index).find((item) => item.id === id)?.disabled;
    expect(disabled("hideSheet")).toBe(false);
    expect(disabled("hiddenSheets")).toBe(true);
    await menus.run("hideSheet", "bar");
    expect(p.getSnapshot().sheetId).toBe("inventory");
    expect(disabled("hideSheet")).toBe(true);
    expect(disabled("hiddenSheets")).toBe(false);
    await expect(menus.run("hideSheet", "bar")).rejects.toThrow();
    await menus.run("hiddenSheets", "bar");
    expect(p.getSnapshot().sheetId).toBe("inventory");
    expect(disabled("hideSheet")).toBe(false);
    expect(disabled("hiddenSheets")).toBe(true);
    p.activate("sales");
    expect(p.getSnapshot().sheetId).toBe("sales");
  } finally {
    dispose();
  }
});

it.each(["sheet:download", "sheet:downloadStrict"])(
  "reviews before %s and recovers after Cancel and Show",
  async (id) => {
    const { menus, notify, present, dispose } = fixture();
    const dialect = id === "sheet:downloadStrict" ? "strict" : "transitional";
    vi.mocked(save).mockClear();
    vi.mocked(exportXlsx)
      .mockClear()
      .mockResolvedValueOnce(new ArrayBuffer(16));
    vi.mocked(reviewXlsxExport).mockClear().mockResolvedValueOnce({
      mode: "formatted",
      dialect,
      openingSheet: "Inventory",
      hidden: 1,
      veryHidden: 0,
    });
    try {
      await menus.run("hideSheet", "bar");
      await menus.run(id, "bar");
      expect(present).toHaveBeenCalledExactlyOnceWith(
        expect.objectContaining({
          title: "Download hidden sheets?",
          action: "Download",
          detail: expect.objectContaining({
            dialect,
            openingSheet: "Inventory",
          }),
        }),
      );
      expect(notify).not.toHaveBeenCalled();
      expect(exportXlsx).not.toHaveBeenCalled();
      expect(save).not.toHaveBeenCalled();
      await menus.run("hiddenSheets", "bar");
      await menus.run(id, "bar");
      expect(reviewXlsxExport).toHaveBeenCalledOnce();
      expect(save).toHaveBeenCalledOnce();
    } finally {
      dispose();
    }
  },
);

it("reports one unsupported hidden formula before the disclosure and permits retry", async () => {
  const { menus, notify, present, dispose } = fixture();
  vi.mocked(save).mockClear();
  vi.mocked(exportXlsx).mockClear().mockResolvedValueOnce(new ArrayBuffer(16));
  const problem =
    "Cannot safely export cell B2 on a hidden worksheet. This formula is outside the XLSX subset.";
  vi.mocked(reviewXlsxExport)
    .mockReset()
    .mockRejectedValueOnce(Error(problem))
    .mockResolvedValueOnce({
      mode: "formatted",
      dialect: "transitional",
      openingSheet: "Inventory",
      hidden: 1,
      veryHidden: 0,
    });
  try {
    await menus.run("hideSheet", "bar");
    await menus.run("sheet:download", "bar");
    expect(present).not.toHaveBeenCalled();
    expect(notify).toHaveBeenCalledExactlyOnceWith({
      severity: "error",
      summary: problem,
    });
    expect(exportXlsx).not.toHaveBeenCalled();
    present.mockImplementationOnce((q) => q.answer("accept"));
    await menus.run("sheet:download", "bar");
    expect(present).toHaveBeenCalledOnce();
    expect(save).toHaveBeenCalledOnce();
  } finally {
    dispose();
  }
});
