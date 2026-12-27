// @vitest-environment jsdom
import { bindSheetStrip, chooseHiddenSheet } from "@dattum/dom";
import { SheetStrip } from "@dattum/react";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  sheetCommand,
  sheetVisibilityCommands,
  createRestorableWorkbook,
} from "@dattum/core";
import { expect, it, vi, afterEach } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";

afterEach(() => {
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

function setup(hidden = false, changeVisibility = false) {
  const { editor, sheets, entry, visibility } = createAuthoredWorkbook({
    source: "new",
    sheets: true,
    visibility: changeVisibility,
    workbook: createWorkbook(
      hidden
        ? [
            { id: "r", name: "Rates", visibility: "hidden" },
            { id: "a", name: "Orders" },
            { id: "i", name: "Internal", visibility: "veryHidden" },
            { id: "b", name: "Catalog" },
          ]
        : [
            { id: "a", name: "Tea  house" },
            { id: "b", name: "Tea house" },
          ],
    ),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const host = document.body.appendChild(document.createElement("div"));
  const actions = () => host.querySelectorAll<HTMLButtonElement>("nav button");
  const add = sheetCommand(sheets, p);
  const release = vi.fn(),
    hold = vi.fn(() => release),
    onActivate = vi.fn(),
    onError = vi.fn();
  const options = { hold, add, onActivate, onError };
  const open = () => {
    actions()[1].click();
    const dialog = host.querySelector("dialog")!;
    expect(dialog.open).toBe(true);
    return dialog;
  };
  Object.defineProperties(window.HTMLDialogElement.prototype, {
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
  return { host, actions, editor, add, options, release, open, p, visibility };
}
it.each(["dom", "react"])(
  "releases a modal, ignores stale clicks and retains the current draft with %s",
  (mode) => {
    const { host, actions, editor, p, options, release, open } = setup();
    const mount = () => {
      if (mode === "dom") return bindSheetStrip(host, p, options).dispose;
      const root = createRoot(host);
      flushSync(() =>
        root.render(<SheetStrip presenter={p} options={options} />),
      );
      return () => root.unmount();
    };
    const dispose = mount();
    expect([...actions()].map((x) => x.textContent).slice(2)).toEqual([
      "1 · Tea  house",
      "2 · Tea house",
    ]);
    actions()[0].click();
    expect(editor.getWorkbook().sheets).toHaveLength(3);
    const added = p.getSnapshot().sheetId;
    expect(options.onActivate).toHaveBeenCalledWith(added);
    actions()[2].click();
    const first = open();
    const stale = first.querySelectorAll<HTMLElement>('[role="option"]')[2];
    expect(stale.textContent).toBe("3 · Sheet 1");
    editor.undo();
    expect(first.open).toBe(false);
    expect(release).toHaveBeenCalledTimes(1);
    stale.click();
    expect(p.getSnapshot().sheetId).toBe("a");
    const second = open();
    const next = second.querySelectorAll<HTMLElement>('[role="option"]')[1];
    p.draft("pending");
    expect(second.open).toBe(false);
    expect(release).toHaveBeenCalledTimes(2);
    next.click();
    expect([...actions()].every((el) => el.disabled)).toBe(true);
    expect(p.getSnapshot()).toMatchObject({ sheetId: "a", draft: "pending" });
    p.cancel();
    const current = open();
    const detached = actions()[0];
    dispose();
    expect(current.open).toBe(false);
    expect(release).toHaveBeenCalledTimes(3);
    detached.click();
    expect(editor.getWorkbook().sheets).toHaveLength(2);
    expect(host.textContent).toBe("");
    p.dispose();
  },
);
it("blocks stale view changes, reports denied edits and never creates implicitly", () => {
  const { host, actions, editor, p, options } = setup();
  const strip = bindSheetStrip(host, p, {
    ...options,
    beforeSwitch() {
      p.draft("keep");
    },
  });
  actions()[3].click();
  expect(p.getSnapshot()).toMatchObject({ sheetId: "a", draft: "keep" });
  p.cancel();
  const stop = editor.registerValidator(() => {
    throw Error("Writer busy");
  });
  actions()[0].click();
  expect(options.onError).toHaveBeenCalledWith(
    expect.objectContaining({ message: "Writer busy" }),
  );
  expect(options.onActivate).not.toHaveBeenCalled();
  stop();
  strip.dispose();
  const read = bindSheetStrip(host, p);
  expect(actions()[0].disabled).toBe(true);
  expect(actions()[1].disabled).toBe(false);
  actions()[0].click();
  expect(editor.getWorkbook().sheets).toHaveLength(2);
  read.dispose();
  p.dispose();
});

it("can be unmounted from the picker focus event without leaking a window listener", () => {
  const { p, host, options, actions, release } = setup();
  const added = vi.spyOn(window, "addEventListener");
  const removed = vi.spyOn(window, "removeEventListener");
  const strip = bindSheetStrip(host, p, options);
  host.addEventListener("focusin", () => strip.dispose(), { once: true });
  actions()[1].click();
  expect(release).toHaveBeenCalledOnce();
  const resize = added.mock.calls.filter(([name]) => name === "resize");
  for (const [, fn] of resize)
    expect(
      removed.mock.invocationCallOrder[
        removed.mock.calls.findIndex(
          ([name, cb]) => name === "resize" && cb === fn,
        )
      ],
    ).toBeGreaterThan(
      added.mock.invocationCallOrder[
        added.mock.calls.findIndex(
          ([name, cb]) => name === "resize" && cb === fn,
        )
      ],
    );
  expect(host.children).toHaveLength(0);
  p.dispose();
});

it("respects a new draft started synchronously by another listener on activation", () => {
  const { p, host, options, actions } = setup();
  const strip = bindSheetStrip(host, p, options);
  const stop = p.subscribe(() => {
    stop();
    p.draft("new");
  });
  actions()[3].click();
  expect(p.getSnapshot()).toMatchObject({ sheetId: "b", draft: "new" });
  expect(options.onActivate).not.toHaveBeenCalled();
  strip.dispose();
  p.dispose();
});

it("finishes teardown even if a host cannot release an activation hold", () => {
  const { p, host, options, release, open } = setup();
  release.mockImplementation(() => {
    throw Error("Host disconnected");
  });
  const strip = bindSheetStrip(host, p, options);
  open();
  strip.dispose();
  expect(host.children).toHaveLength(0);
  expect(release).toHaveBeenCalledOnce();
  p.dispose();
});

it("only exposes an alert while a command error needs attention", () => {
  const { p, host, actions, editor, add } = setup();
  const strip = bindSheetStrip(host, p, { add });
  const alert = () => host.querySelector("[role=alert]:not([hidden])");
  expect(alert()).toBeNull();
  const stop = editor.registerValidator(() => {
    throw Error("Writer busy");
  });
  actions()[0].click();
  expect(alert()?.textContent).toBe("Writer busy");
  stop();
  actions()[0].click();
  expect(alert()).toBeNull();
  strip.dispose();
  p.dispose();
});
it.each(["dom", "react"])(
  "only renders visible tabs and picker options in %s",
  (mode) => {
    const { host, actions, p, options, open, editor } = setup(true);
    const mount = () => {
      if (mode === "dom") return bindSheetStrip(host, p, options).dispose;
      const root = createRoot(host);
      flushSync(() =>
        root.render(<SheetStrip presenter={p} options={options} />),
      );
      return () => root.unmount();
    };
    const dispose = mount();
    try {
      expect(
        [...actions()].slice(2).map((button) => button.textContent),
      ).toEqual(["Orders", "Catalog"]);
      expect(actions()[2].getAttribute("aria-pressed")).toBe("true");
      actions()[3].click();
      expect(p.getSnapshot().sheetId).toBe("b");
      expect(actions()[3].getAttribute("aria-pressed")).toBe("true");
      const dialog = open();
      const optionsInDialog = () => [
        ...dialog.querySelectorAll<HTMLElement>('[role="option"]'),
      ];
      expect(optionsInDialog().map((row) => row.textContent)).toEqual([
        "Orders",
        "Catalog",
      ]);
      expect(host.innerHTML).not.toMatch(/Rates|Internal/);
      const input = dialog.querySelector("input")!;
      input.value = "rates";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      expect(optionsInDialog()).toEqual([]);
      expect(dialog.textContent).toContain("No matching sheets");
      input.value = "orders";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      optionsInDialog()[0].click();
      expect(p.getSnapshot().sheetId).toBe("a");
      actions()[0].click();
      expect([...actions()].slice(2).map((b) => b.textContent)).toEqual([
        "Orders",
        "Catalog",
        "Sheet 1",
      ]);
      const removed = actions()[4];
      editor.undo();
      expect(p.getSnapshot().sheetId).toBe("b");
      const before = p.getSnapshot();
      removed.click();
      expect(p.getSnapshot()).toBe(before);
      expect(host.innerHTML).not.toMatch(/Rates|Internal/);
    } finally {
      dispose();
      p.dispose();
    }
  },
);

it.each(["dom", "react"])(
  "shares visibility actions in All sheets while keeping %s strip order and focus",
  async (mode) => {
    const { host, actions, editor, options, p, visibility, open } = setup(
      true,
      true,
    );
    const commands = sheetVisibilityCommands(visibility!, p, (search) =>
      chooseHiddenSheet(host, search),
    );
    const beforeSwitch = vi.fn();
    const controls = { ...options, beforeSwitch, visibility: commands };
    const mount = () => {
      if (mode === "dom") return bindSheetStrip(host, p, controls).dispose;
      const root = createRoot(host);
      flushSync(() =>
        root.render(<SheetStrip presenter={p} options={controls} />),
      );
      return () => root.unmount();
    };
    const dispose = mount();
    const labels = () =>
      [...actions()].map((b) => b.getAttribute("aria-label"));
    const button = (dialog: HTMLDialogElement, text: string) =>
      [...dialog.querySelectorAll("button")].find(
        (b) => b.textContent === text,
      )!;
    try {
      expect(labels()).toEqual([
        "Add sheet",
        "All sheets",
        "Orders",
        "Catalog",
      ]);
      const first = open();
      expect(first.textContent).not.toMatch(/Rates|Internal/);
      const hide = button(first, "Hide sheet");
      expect(hide.disabled).toBe(false);
      hide.click();
      expect(beforeSwitch).toHaveBeenCalledWith("a");
      expect(options.onActivate).toHaveBeenCalledWith("b");
      expect(labels()).toEqual(["Add sheet", "All sheets", "Catalog"]);
      const next = open();
      expect(button(next, "Hide sheet").disabled).toBe(true);
      expect(next.textContent).toMatch(/keep one worksheet visible/i);
      button(next, "Hidden sheets").click();
      const picker = host.querySelector("dialog")!;
      expect(picker.getAttribute("aria-label")).toBe("Hidden sheets");
      expect(picker.textContent).not.toMatch(/Internal/);
      const choices = [
        ...picker.querySelectorAll<HTMLElement>('[role="option"]'),
      ];
      expect(choices.map((n) => n.textContent)).toEqual(["Rates", "Orders"]);
      choices[1].click();
      await vi.waitFor(() =>
        expect(labels()).toEqual([
          "Add sheet",
          "All sheets",
          "Orders",
          "Catalog",
        ]),
      );
      expect(p.getSnapshot()).toMatchObject({ sheetId: "b", revision: 2 });
      expect(options.onActivate).toHaveBeenCalledTimes(1);
      expect(options.onError).not.toHaveBeenCalled();
      hide.click();
      expect(editor.getChangeRevision()).toBe(2);
      expect(host.querySelector("dialog")).toBeNull();
    } finally {
      dispose();
      p.dispose();
    }
  },
);

it("keeps the imported picker Show-only and refuses detached buttons after activation", () => {
  const { host, p: base, open, editor: seed } = setup(true);
  const { editor, visibility } = createRestorableWorkbook({
    source: "unprotected-import",
    workbook: seed.getWorkbook(),
  });
  const p = createWorkbookPresenter(editor);
  const choose = vi.fn();
  const controls = sheetVisibilityCommands(visibility, p, choose);
  const strip = bindSheetStrip(host, p, { visibility: controls });
  try {
    const first = open();
    expect(first.textContent).not.toContain("Hide sheet");
    const show = [...first.querySelectorAll("button")].find(
      (n) => n.textContent === "Hidden sheets",
    )!;
    expect(show.disabled).toBe(false);
    p.activate("b");
    show.click();
    expect(choose).not.toHaveBeenCalled();
    expect(p.getSnapshot().revision).toBe(0);
  } finally {
    strip.dispose();
    p.dispose();
    base.dispose();
  }
});

it.each(["disconnect", "navigation", "reopen"] as const)(
  "cancels the strip command on %s when releasing a hold",
  (mode) => {
    const { editor, p, options, open, host, release, visibility } = setup(
      false,
      true,
    );
    const commands = sheetVisibilityCommands(visibility!, p, () => undefined);
    const strip = bindSheetStrip(host, p, { ...options, visibility: commands });
    release.mockImplementationOnce(() => {
      if (mode === "disconnect") throw Error("Disconnected");
      if (mode === "navigation") p.activate("b");
      if (mode === "reopen") open();
    });
    try {
      const first = open();
      const hide = [...first.querySelectorAll("button")].find(
        (b) => b.textContent === "Hide sheet",
      )!;
      hide.click();
      expect(editor.getChangeRevision()).toBe(0);
      expect(options.onActivate).not.toHaveBeenCalled();
      if (mode === "disconnect")
        expect(options.onError).toHaveBeenCalledWith(
          expect.objectContaining({ message: "Disconnected" }),
        );
      if (mode === "reopen")
        expect(host.querySelector("dialog")?.open).toBe(true);
    } finally {
      strip.dispose();
      p.dispose();
    }
  },
);

it("reevaluates both commands in an open picker without replacing the search field", () => {
  const { host, p, open, options, visibility } = setup(true, true);
  let blocked = true;
  const commands = sheetVisibilityCommands(
    visibility!,
    p,
    () => undefined,
    () => blocked,
  );
  const strip = bindSheetStrip(host, p, { ...options, visibility: commands });
  try {
    const first = open();
    const field = first.querySelector("input")!;
    field.value = "Cat";
    field.dispatchEvent(new Event("input"));
    const controls = [
      ...first.querySelectorAll<HTMLButtonElement>("footer button"),
    ];
    expect(controls.map((b) => b.disabled)).toEqual([true, true]);
    blocked = false;
    strip.refresh();
    expect(controls.map((b) => b.disabled)).toEqual([false, false]);
    blocked = true;
    strip.refresh();
    expect(controls.map((b) => b.disabled)).toEqual([true, true]);
    expect(document.activeElement).toBe(field);
    expect(field.value).toBe("Cat");
    expect(first.querySelector('[role="option"]')?.textContent).toBe("Catalog");
  } finally {
    strip.dispose();
    p.dispose();
  }
});

it("reserves the measured footer height for wrapped tab labels on a top-mounted strip", () => {
  const { host, p, open, options, visibility } = setup(true, true);
  visibility!.hide!(0, "b");
  const strip = bindSheetStrip(host, p, {
    ...options,
    visibility: sheetVisibilityCommands(visibility!, p, () => undefined),
  });
  try {
    const first = open();
    const withoutFooter = parseFloat(first.style.maxHeight);
    Object.defineProperty(first.querySelector("footer")!, "offsetHeight", {
      value: 96,
    });
    window.dispatchEvent(new Event("resize"));
    expect(parseFloat(first.style.maxHeight)).toBe(withoutFooter + 96);
  } finally {
    strip.dispose();
    p.dispose();
  }
});
