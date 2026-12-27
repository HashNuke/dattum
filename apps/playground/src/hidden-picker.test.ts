// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  sheetVisibilityCommands,
} from "@dattum/core";
import { chooseHiddenSheet } from "@dattum/dom";

afterEach(() => {
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

function setup() {
  const { editor, visibility } = createAuthoredWorkbook({
    source: "new",
    visibility: true,
    workbook: createWorkbook([
      { id: "a", name: "Sales" },
      { id: "locked", name: "Internal", visibility: "veryHidden" },
      ...Array.from({ length: 50 }, (_, i) => ({
        id: "s" + i,
        name: "Report " + (i + 1),
        visibility: "hidden" as const,
      })),
      { id: "last", name: "Report", visibility: "hidden" },
    ]),
  });
  const p = createWorkbookPresenter(editor);
  const host = document.body.appendChild(document.createElement("section"));
  const controller = new AbortController();
  Object.defineProperties(HTMLDialogElement.prototype, {
    showModal: {
      configurable: true,
      value(this: HTMLDialogElement) {
        this.open = true;
        this.querySelector("input")?.focus();
      },
    },
    close: {
      configurable: true,
      value(this: HTMLDialogElement) {
        this.open = false;
        this.dispatchEvent(new Event("close"));
      },
    },
  });
  const { show } = sheetVisibilityCommands(visibility, p, (search) =>
    chooseHiddenSheet(host, search, controller.signal),
  );
  const open = () =>
    show.run({ origin: "bar", snapshot: p.getSnapshot(), presenter: p });
  const input = () => host.querySelector("input")!;
  const rows = () => [...host.querySelectorAll<HTMLElement>('[role="option"]')];
  const key = (key: string) =>
    input().dispatchEvent(
      new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }),
    );
  return { host, p, editor, controller, open, input, rows, key };
}

it("discloses ordinary hidden choices only inside the requested picker and reaches the last match by keyboard", async () => {
  const { host, p, editor, open, input, key, rows } = setup();
  try {
    expect(host.textContent).toBe("");
    const done = open();
    expect(host.querySelector("dialog")?.getAttribute("aria-label")).toBe(
      "Hidden sheets",
    );
    expect(document.activeElement).toBe(input());
    expect(input().getAttribute("aria-label")).toBe("Search hidden sheets");
    expect(host.textContent).not.toMatch(/Internal|Sales/);
    expect(rows().length).toBe(50);
    expect(host.textContent).toContain("Choose a sheet to show");
    const old = rows()[0];
    key("PageDown");
    expect(rows().map((r) => r.textContent)).toEqual(["Report"]);
    expect(input().getAttribute("aria-activedescendant")).toBe(rows()[0].id);
    old.click();
    expect(host.querySelector("dialog")?.open).toBe(true);
    key("PageUp");
    expect(rows()).toHaveLength(50);
    key("PageDown");
    key("Enter");
    await done;
    expect(editor.getWorkbook().sheets.at(-1)?.visibility).toBeUndefined();
    expect(host.querySelector("dialog")).toBeNull();
    expect(p.getSnapshot().sheetId).toBe("a");
  } finally {
    p.dispose();
  }
});

it("resets pages on search and lets pointer users choose the highlighted result", async () => {
  const { host, p, open, input, rows, editor } = setup();
  try {
    const done = open();
    const button = (name: string) =>
      host.querySelector<HTMLButtonElement>('[aria-label="' + name + '"]')!;
    button("Next hidden sheets").click();
    expect(rows()).toHaveLength(1);
    button("Previous hidden sheets").click();
    expect(rows()).toHaveLength(50);
    button("Next hidden sheets").click();
    input().value = "Internal";
    input().dispatchEvent(new Event("input"));
    expect(rows()).toHaveLength(0);
    expect(host.textContent).toContain("No matching sheets");
    input().value = "Report 22";
    input().dispatchEvent(new Event("input"));
    expect(rows()).toHaveLength(1);
    rows()[0].click();
    await done;
    expect(
      editor.getWorkbook().sheets.find((s) => s.id === "s21")?.visibility,
    ).toBeUndefined();
  } finally {
    p.dispose();
  }
});

it.each(["escape", "abort", "before", "focus", "native"] as const)(
  "releases the hidden picker on %s and ignores detached choices",
  async (mode) => {
    const { host, p, controller, open, key, rows, editor } = setup();
    try {
      if (mode === "before") controller.abort();
      if (mode === "focus")
        host.addEventListener("focusin", () => controller.abort(), {
          once: true,
        });
      const done = open();
      const old = rows()[0];
      if (mode === "abort") controller.abort();
      if (mode === "escape") key("Escape");
      if (mode === "native") host.querySelector("dialog")!.close();
      old?.click();
      await done;
      expect(host.querySelector("dialog")).toBeNull();
      expect(editor.getWorkbook().revision).toBe(0);
    } finally {
      p.dispose();
    }
  },
);

it.each(["click", "Enter"] as const)(
  "rejects %s once a native close queues its event",
  async (mode) => {
    const { host, p, open, rows, key, editor } = setup();
    try {
      const done = open();
      const dialog = host.querySelector("dialog")!;
      dialog.open = false;
      if (mode === "click") rows()[0].click();
      else key("Enter");
      dialog.dispatchEvent(new Event("close"));
      await done;
      expect(editor.getChangeRevision()).toBe(0);
      expect(host.querySelector("dialog")).toBeNull();
    } finally {
      p.dispose();
    }
  },
);

it("keeps the active row visible after a smaller viewport clips the results", async () => {
  const { host, p, open, rows, key } = setup();
  try {
    const done = open();
    key("End");
    const list = host.querySelector<HTMLElement>('[role="listbox"]')!;
    const selected = rows().at(-1)!;
    vi.spyOn(list, "getBoundingClientRect").mockReturnValue(
      new DOMRect(10, 100, 250, 160),
    );
    vi.spyOn(selected, "getBoundingClientRect").mockReturnValue(
      new DOMRect(10, 332, 250, 38),
    );
    window.dispatchEvent(new Event("resize"));
    expect(list.scrollTop).toBe(110);
    key("Escape");
    await done;
  } finally {
    p.dispose();
  }
});
