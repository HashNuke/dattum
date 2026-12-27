// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookPresenter,
  createRestorableWorkbook,
  type Workbook,
} from "@dattum/core";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { renderToStaticMarkup } from "react-dom/server";
import { tableSample } from "../../../packages/xlsx/table-sample";
import { readLocalXlsx } from "./local-xlsx";
import { createCopyReview } from "./preserved-copy";
import { Downloads, WorkbookView } from "./WorkbookPanel";
import { save } from "./save";

vi.mock("./save", () => ({ save: vi.fn() }));

function sample() {
  const book = tableSample();
  return {
    ...book,
    sheets: book.sheets.map((s) =>
      s.id === "sales" ? { ...s, visibility: "veryHidden" as const } : s,
    ),
  };
}

function open(activeSheetId?: string, workbook: Workbook = sample()) {
  const file = {
    name: "example.xlsx",
    size: 4,
    arrayBuffer: async () => new Uint8Array([5, 2, 7, 9]).buffer,
  } as File;
  return readLocalXlsx(
    file,
    {
      inputLimit: 8,
      exportXlsx: vi.fn(),
      preparePreservedXlsx: vi.fn(),
      importXlsx: async () => ({
        workbook,
        activeSheetId,
        dialect: "strict",
        declaration: "strict",
        edition: "unknown",
        warnings: [],
        blocked: [],
        observedParts: [
          {
            path: "xl/worksheet/PrivatePath.xml",
            id: "PrivateLink",
            type: "worksheet",
            owner: "xl/workbook.xml",
            contentType: "xml",
          },
        ],
        decodeMs: 0,
        deliveryMs: 0,
      }),
    },
    new AbortController().signal,
    () => {},
  );
}

it("rejects a host's hidden opening ID like a missing one before publishing", async () => {
  await expect(open("sales")).rejects.toMatchObject({ code: "open" });
});

it("owns a stable source roster including hidden sheets when the provider reuses its array", async () => {
  const workbook = sample(),
    session = await open(undefined, workbook);
  try {
    workbook.sheets.shift();
    expect(session.workbook.sheets).toHaveLength(2);
    expect(session.workbook).toBe(session.source.getWorkbook());
  } finally {
    session.presenter.dispose();
  }
});

it.each(["sales", "stock"])(
  "omits a pivot with source %s and a hidden endpoint, including raw file labels",
  async (sourceSheetId) => {
    const session = await open();
    try {
      expect(session.presenter.getSnapshot().sheetId).toBe("stock");
      const html = renderToStaticMarkup(
        <Downloads
          session={{
            ...session,
            activeSheetId: "sales",
            pivot: {
              sourceSheetId,
              sheetId: sourceSheetId === "sales" ? "stock" : "sales",
              range: "A1:B3",
              definition: {
                row: "Region",
                column: "Product",
                value: "Revenue",
                aggregate: "sum",
              },
            },
          }}
        />,
      );
      expect(html).not.toMatch(
        /Sales|Amount|PrivatePath|PrivateLink|Revenue|Region|Product|Original opens/,
      );
      expect(html).toContain("Inventory");
      expect(html).toContain("Stock!A1:B3");
      expect(html).toContain("1 source part");
      expect(html).toContain("1 PivotTable");
    } finally {
      session.presenter.dispose();
    }
  },
);

it("shows only visible worksheet buttons and discloses hidden data before a deliberate original download", async () => {
  vi.mocked(save).mockClear();
  const session = await open();
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  try {
    flushSync(() => root.render(<WorkbookView session={session} />));
    expect(
      [...host.querySelectorAll(".dattum-sheets button[aria-pressed]")].map(
        (b) => b.textContent,
      ),
    ).toEqual(["Stock"]);
    expect(
      host.querySelector('button[aria-label="All sheets"]'),
    ).not.toBeNull();
    expect(host.innerHTML).not.toContain("Sales");
    expect(host.textContent).toContain("1 hidden worksheet");
    expect(host.textContent).toMatch(/original.*hidden/i);
    const button = (label: string) =>
      [...host.querySelectorAll("button")].find((b) => b.textContent === label);
    expect(button("Check edited copy")).toBeUndefined();
    expect(button("Download data-only copy")?.disabled).toBe(true);
    expect(save).not.toHaveBeenCalled();
    button("Download original")!.click();
    expect(save).toHaveBeenCalledExactlyOnceWith(
      session.original,
      "original.xlsx",
    );
    expect([...new Uint8Array(session.original)]).toEqual([5, 2, 7, 9]);
  } finally {
    root.unmount();
    host.remove();
    session.presenter.dispose();
  }
});

it.each([
  ["source", sample()],
  ["current", sample()],
  [
    "source",
    { ...tableSample(), sourceHiddenSheets: { hidden: 1, veryHidden: 0 } },
  ],
  [
    "current",
    { ...tableSample(), sourceHiddenSheets: { hidden: 1, veryHidden: 0 } },
  ],
] as const)(
  "refuses edited-copy checks if only the %s workbook has hidden data or original counts (case %#)",
  async (which, hidden) => {
    const session = await open(
      undefined,
      which === "source" ? tableSample() : hidden,
    );
    const altered = {
      ...session,
      workbook: which === "source" ? hidden : tableSample(),
    };
    const review = createCopyReview(altered);
    const stop = review.subscribe(() => {});
    try {
      await review.prepare();
      expect(session.preserve).not.toHaveBeenCalled();
      expect(review.getSnapshot().status).toBe("idle");
      const html = renderToStaticMarkup(<Downloads session={altered} />);
      if (which === "source") {
        expect(html).toContain("The original contains 1 hidden worksheet");
        expect(html).not.toContain("PrivatePath");
      }
      expect(html).not.toContain("Check edited copy");
      expect(html).toMatch(/disabled=""[^>]*>Download data-only copy/);
    } finally {
      stop();
      session.presenter.dispose();
    }
  },
);

it("keeps the file totals without exposing individual paths or relationships in the inspector", async () => {
  const { readFileSync } = await import("node:fs");
  const { makeInventory } =
    await import("../../../packages/xlsx/src/inventory");
  const { readReport } = await import("../../../packages/xlsx/src/report");
  const bytes = new Uint8Array(
    readFileSync("packages/xlsx/fixtures/hidden-transitional.xlsx"),
  );
  const report = readReport(await makeInventory(bytes));
  const inspect = vi.fn(async () => ({
    ...report,
    deliveryMs: 1,
    inspectMs: 1,
    reportBytes: 1200,
  }));
  const session = await open();
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const original = HTMLDialogElement.prototype.showModal;
  HTMLDialogElement.prototype.showModal = function () {
    this.open = true;
  };
  try {
    flushSync(() =>
      root.render(
        <Downloads session={{ ...session, original: bytes.buffer, inspect }} />,
      ),
    );
    flushSync(() =>
      host.querySelector<HTMLButtonElement>(".inspect-file")!.click(),
    );
    const modal = document.querySelector("dialog")!;
    await vi.waitFor(() =>
      expect(modal.textContent).toContain(report.parts.length + " parts"),
    );
    expect(modal.querySelector(".parts-body")).toBeNull();
    expect(modal.textContent).toContain("hidden worksheet");
    expect(modal.textContent).not.toContain("workbook.xml");
  } finally {
    root.unmount();
    host.remove();
    session.presenter.dispose();
    if (original) HTMLDialogElement.prototype.showModal = original;
    else Reflect.deleteProperty(HTMLDialogElement.prototype, "showModal");
  }
});

it("requires a fresh original-download activation on a same-name session replacement", async () => {
  vi.mocked(save).mockClear();
  const first = await open(undefined, tableSample()),
    second = await open();
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const original = () =>
    [...host.querySelectorAll("button")].find(
      (b) => b.textContent === "Download original",
    )!;
  try {
    flushSync(() => root.render(<Downloads session={first} />));
    const previous = original();
    previous.focus();
    previous.dispatchEvent(
      new KeyboardEvent("keydown", { key: " ", code: "Space", bubbles: true }),
    );
    flushSync(() => root.render(<Downloads session={second} />));
    expect(previous.isConnected).toBe(false);
    expect(document.activeElement).not.toBe(original());
    previous.click();
    expect(save).not.toHaveBeenCalled();
    original().click();
    expect(save).toHaveBeenCalledOnce();
    expect(vi.mocked(save).mock.calls[0][0]).toBe(second.original);
  } finally {
    root.unmount();
    host.remove();
    first.presenter.dispose();
    second.presenter.dispose();
  }
});

it("lets Go to cell land on a visible qualified address without distinguishing hidden and missing targets", async () => {
  const session = await open(
    "c",
    createWorkbook([
      { id: "r", name: "Rates", visibility: "hidden" },
      { id: "o", name: "Order's log" },
      { id: "i", name: "Internal", visibility: "veryHidden" },
      { id: "c", name: "Catalog" },
    ]),
  );
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  try {
    flushSync(() => root.render(<WorkbookView session={session} />));
    const field = host.querySelector<HTMLInputElement>(
      '[aria-label="Go to cell"]',
    )!;
    const jump = (address: string) => {
      field.focus();
      field.value = address;
      flushSync(() =>
        field.form!.dispatchEvent(
          new Event("submit", { bubbles: true, cancelable: true }),
        ),
      );
      return host.querySelector('.work > [role="alert"]')?.textContent;
    };
    const initial = session.presenter.getSnapshot();
    const missing = jump("Missing!C2");
    expect(missing).toBeTruthy();
    expect(jump("Rates!C2")).toBe(missing);
    expect(jump("'Internal'!$C$2")).toBe(missing);
    expect(document.activeElement).toBe(field);
    expect(session.presenter.getSnapshot()).toBe(initial);
    expect(jump("'Order''s log'!$C$2")).toBeUndefined();
    expect(session.presenter.getSnapshot()).toMatchObject({
      sheetId: "o",
      selection: { row: 1, column: 2 },
      canUndo: false,
    });
    expect(jump("Catalog!A1:B3")).toBeTruthy();
    expect(session.presenter.getSnapshot().sheetId).toBe("o");
    expect(jump("C3")).toBeUndefined();
    expect(session.presenter.getSnapshot().selection).toEqual({
      row: 2,
      column: 2,
    });
  } finally {
    root.unmount();
    host.remove();
    session.presenter.dispose();
  }
});

async function restorable(extra: boolean) {
  const book = createWorkbook([
    { id: "r", name: "Rates", visibility: "hidden" },
    { id: "o", name: "Orders" },
    ...(extra
      ? [{ id: "s", name: "Restricted", visibility: "veryHidden" as const }]
      : []),
    { id: "c", name: "Catalog" },
  ]);
  const session = await open("c", book);
  session.presenter.dispose();
  const { editor, visibility } = createRestorableWorkbook({
    source: "unprotected-import",
    workbook: session.workbook,
  });
  const presenter = createWorkbookPresenter(editor);
  presenter.activate("c");
  return { ...session, presenter, source: editor, visibility };
}

it.each([false, true])(
  "reports the remaining count separately from the original after Show, undo and redo (veryHidden %s)",
  async (extra) => {
    const session = await restorable(extra);
    const host = document.body.appendChild(document.createElement("section"));
    const root = createRoot(host);
    const { showModal, close } = HTMLDialogElement.prototype;
    HTMLDialogElement.prototype.showModal = function () {
      this.open = true;
    };
    HTMLDialogElement.prototype.close = function () {
      this.open = false;
      this.dispatchEvent(new Event("close"));
    };
    const find = (text: string) =>
      [...host.querySelectorAll("button")].find((b) => b.textContent === text);
    const tabs = () =>
      [...host.querySelectorAll(".dattum-sheets button[aria-pressed]")].map(
        (b) => b.textContent,
      );
    const count = extra ? 2 : 1;
    vi.mocked(save).mockClear();
    try {
      flushSync(() => root.render(<WorkbookView session={session} />));
      expect(tabs()).toEqual(["Orders", "Catalog"]);
      expect(host.innerHTML).not.toMatch(/Rates|Restricted|Hide sheet/);
      expect(find("Hidden sheets")?.ariaDisabled).toBe("false");
      expect(host.textContent).toContain(count + " hidden in this session");
      find("Hidden sheets")!.click();
      const picker = document.querySelector<HTMLDialogElement>(
        'dialog[aria-label="Hidden sheets"]',
      )!;
      expect(picker.open).toBe(true);
      expect(picker.textContent).toContain("Rates");
      expect(picker.innerHTML).not.toContain("Restricted");
      picker.querySelector<HTMLElement>('[role="option"]')!.click();
      await vi.waitFor(() =>
        expect(tabs()).toEqual(["Rates", "Orders", "Catalog"]),
      );
      expect(session.presenter.getSnapshot().sheetId).toBe("c");
      expect(host.textContent).toContain(
        "The original contains " + count + " hidden worksheet",
      );
      expect(host.textContent).toContain(count - 1 + " hidden in this session");
      expect(find("Hidden sheets")?.ariaDisabled).toBe("true");
      find("Hidden sheets")!.click();
      expect(document.querySelector("dialog")).toBeNull();
      expect(find("Download data-only copy")?.disabled).toBe(true);
      expect(find("Check edited copy")).toBeUndefined();
      expect(save).not.toHaveBeenCalled();
      find("Download original")!.click();
      expect(save).toHaveBeenCalledExactlyOnceWith(
        session.original,
        "original.xlsx",
      );
      flushSync(() => session.presenter.undo());
      expect(tabs()).toEqual(["Orders", "Catalog"]);
      expect(host.textContent).toContain(count + " hidden in this session");
      expect(find("Hidden sheets")?.ariaDisabled).toBe("false");
      flushSync(() => session.presenter.redo());
      expect(host.textContent).toContain(count - 1 + " hidden in this session");
      expect(find("Hidden sheets")?.ariaDisabled).toBe("true");
    } finally {
      root.unmount();
      host.remove();
      session.presenter.dispose();
      if (showModal) HTMLDialogElement.prototype.showModal = showModal;
      else Reflect.deleteProperty(HTMLDialogElement.prototype, "showModal");
      if (close) HTMLDialogElement.prototype.close = close;
      else Reflect.deleteProperty(HTMLDialogElement.prototype, "close");
    }
  },
);
