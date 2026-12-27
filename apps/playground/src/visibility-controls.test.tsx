// @vitest-environment jsdom
import { expect, it, vi, afterEach } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createWorkspace } from "./workspace";
import { useSheetVisibility } from "./visibility-controls";
import { WorksheetNotice } from "./WorksheetNotice";
import type { MenuCommand } from "@dattum/core";

afterEach(() => document.body.replaceChildren());

function setup() {
  const desk = createWorkspace();
  const doc = desk.getSnapshot().active;
  if (doc.origin !== "authored") throw Error();
  const { presenter: p, visibility, editor } = doc;
  const host = document.body.appendChild(document.createElement("section"));
  const root = createRoot(host);
  const release = vi.fn();
  const hold = vi.fn(() => release);
  const notify = vi.fn();
  let controls!: ReturnType<typeof useSheetVisibility>;
  let blocked = false;
  function Surface() {
    controls = useSheetVisibility(p, visibility, {
      hold,
      blocked: () => blocked,
      notify,
    });
    return <span>{controls.choosing ? "choosing" : "ready"}</span>;
  }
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
  const render = () => flushSync(() => root.render(<Surface />));
  render();
  const run = (cmd: MenuCommand) =>
    cmd.run({ presenter: p, snapshot: p.getSnapshot(), origin: "bar" });
  return {
    editor,
    p,
    render,
    host,
    hold,
    release,
    notify,
    desk,
    root,
    block: () => (blocked = true),
    run,
    commands: controls.commands!,
  };
}

it("holds an open chooser across a host redraw and announces only successful edits", async () => {
  const {
    editor,
    p,
    render,
    host,
    hold,
    release,
    notify,
    desk,
    root,
    run,
    commands,
  } = setup();
  try {
    await run(commands.hide!);
    expect(notify).toHaveBeenLastCalledWith(
      expect.objectContaining({
        severity: "info",
        undoRevision: 1,
        undoLabel: "Undo hide sheet",
        summary: expect.stringMatching(/hidden/),
      }),
    );
    const pending = run(commands.show);
    const dialog = document.querySelector("dialog")!;
    expect(dialog.open).toBe(true);
    expect(hold).toHaveBeenCalledOnce();
    render();
    expect(document.querySelector("dialog")).toBe(dialog);
    await vi.waitFor(() => expect(host.textContent).toBe("choosing"));
    dialog.querySelector<HTMLElement>('[role="option"]')!.click();
    await pending;
    expect(release).toHaveBeenCalledOnce();
    expect(notify).toHaveBeenCalledTimes(2);
    expect(notify).toHaveBeenLastCalledWith(
      expect.objectContaining({
        severity: "info",
        undoRevision: 2,
        undoLabel: "Undo show sheet",
        summary: expect.stringMatching(/shown/),
      }),
    );
    expect(editor.getWorkbook().revision).toBe(2);
    expect(p.getSnapshot().sheetId).toBe("inventory");
    await vi.waitFor(() => expect(host.textContent).toBe("ready"));
  } finally {
    root.unmount();
    desk.dispose();
  }
});

it.each(["navigation", "unmount", "escape", "block", "replace"] as const)(
  "releases the chooser on %s and declines the previous decision",
  async (mode) => {
    const { p, desk, editor, release, notify, root, run, commands, block } =
      setup();
    try {
      await run(commands.hide!);
      const pending = run(commands.show);
      const dialog = document.querySelector("dialog")!;
      const old = dialog.querySelector<HTMLElement>('[role="option"]')!;
      if (mode === "unmount") root.unmount();
      if (mode === "navigation") p.select({ row: 1, column: 2 });
      if (mode === "escape") dialog.close();
      if (mode === "block") block();
      if (mode === "replace") {
        editor.apply(1, [
          { sheetId: "inventory", row: 1, column: 1, value: 35 },
        ]);
      }
      old.click();
      if (mode === "block") await expect(pending).rejects.toThrow();
      else await pending;
      expect(release).toHaveBeenCalledOnce();
      expect(notify).toHaveBeenCalledTimes(1);
      expect(document.querySelector("dialog")).toBeNull();
      expect(editor.getWorkbook().sheets[0].visibility).toBe("hidden");
    } finally {
      if (mode !== "unmount") root.unmount();
      desk.dispose();
    }
  },
);

it("does not attribute a separate Show in the same turn to a cancelled chooser", async () => {
  const { desk, root, run, commands, notify } = setup();
  try {
    const doc = desk.getSnapshot().active;
    if (doc.origin !== "authored") throw Error();
    await run(commands.hide!);
    const answer = run(commands.show);
    document.querySelector("dialog")!.close();
    await Promise.resolve();
    doc.visibility.show(1, "sales");
    await answer;
    expect(notify).toHaveBeenCalledOnce();
  } finally {
    root.unmount();
    desk.dispose();
  }
});

it("keeps successful edits when notification and activation cleanup fail", async () => {
  const { desk, root, run, commands, notify, editor, release } = setup();
  try {
    notify.mockImplementation(() => {
      throw Error("notification failed");
    });
    release.mockImplementation(() => {
      throw Error("release failed");
    });
    await expect(run(commands.hide!)).resolves.toBeUndefined();
    expect(editor.getWorkbook().revision).toBe(1);
    const answer = run(commands.show);
    document.querySelector<HTMLElement>('dialog [role="option"]')!.click();
    await expect(answer).resolves.toBeUndefined();
    expect(editor.getWorkbook().revision).toBe(2);
    expect(notify).toHaveBeenCalledTimes(2);
    expect(release).toHaveBeenCalledOnce();
  } finally {
    root.unmount();
    desk.dispose();
  }
});

it("preserves acquisition and write errors even if release also throws", async () => {
  const { desk, root, run, commands, notify, editor, hold, release } = setup();
  try {
    await run(commands.hide!);
    hold.mockImplementationOnce(() => {
      throw Error("hold failed");
    });
    await expect(run(commands.show)).rejects.toThrow("hold failed");
    expect(release).not.toHaveBeenCalled();
    const stop = editor.registerValidator(() => {
      throw Error("write failed");
    });
    release.mockImplementation(() => {
      throw Error("release failed");
    });
    const answer = run(commands.show);
    document.querySelector<HTMLElement>('dialog [role="option"]')!.click();
    await expect(answer).rejects.toThrow("write failed");
    stop();
    expect(editor.getWorkbook().revision).toBe(1);
    expect(notify).toHaveBeenCalledOnce();
    expect(release).toHaveBeenCalledOnce();
  } finally {
    root.unmount();
    desk.dispose();
  }
});

it.each(["Undo hide sheet", "Undo show sheet", undefined])(
  "announces %s for the correct revision, with a neutral fallback",
  async (undoLabel) => {
    const { desk, root, run, commands, p, host } = setup();
    try {
      await run(commands.hide!);
      const { revision, sheetId } = p.getSnapshot();
      const message = {
        severity: "info" as const,
        summary: "Updated",
        undoRevision: revision,
        ...(undoLabel && { undoLabel }),
      };
      flushSync(() =>
        root.render(
          <WorksheetNotice
            notice={{ occurrence: 1, message, revision, sheetId }}
            presenter={p}
            dismiss={() => {}}
          />,
        ),
      );
      const control = host.querySelector("button")!;
      expect(control.getAttribute("aria-label")).toBe(
        undoLabel ?? "Undo last change",
      );
      flushSync(() => control.click());
      expect(p.getSnapshot().revision).toBe(revision + 1);
    } finally {
      root.unmount();
      desk.dispose();
    }
  },
);
