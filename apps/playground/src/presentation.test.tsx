// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { StrictMode } from "react";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import {
  createDataGrid,
  createGridPresenter,
  SET_FIELD_COMMAND,
  SELECT_CELL_COMMAND,
  type Editor,
} from "@dattum/core";
import { mountGrid } from "@dattum/dom";
import { Grid, DattumProvider } from "@dattum/react";

function setup() {
  const editor = createDataGrid({
    columns: [{ title: "Item", field: "item" }],
    rows: [
      { id: "1", item: "Tea" },
      { id: "2", item: "Coffee" },
    ],
  });
  const view = createGridPresenter(editor);
  const host = document.createElement("div");
  document.body.append(host);
  return { editor, view, host };
}
const sequence = [
  { type: "select", position: { row: 1, column: 0 } },
  { type: "beginEdit" },
  { type: "changeDraft", text: "Green" },
  { type: "commit" },
] as const;
function press(el: Element, key: string, isComposing = false) {
  el.dispatchEvent(
    new KeyboardEvent("keydown", {
      key,
      isComposing,
      bubbles: true,
      cancelable: true,
    }),
  );
}
it.each(["plain", "react"])(
  "replays the headless sequence through %s",
  (mode) => {
    const { editor, view, host } = setup();
    const reference = setup();
    let unmount: () => void;
    if (mode === "plain") unmount = mountGrid(host, editor, view);
    else {
      const root = createRoot(host);
      flushSync(() =>
        root.render(
          <StrictMode>
            <DattumProvider editor={editor}>
              <Grid presenter={view} />
            </DattumProvider>
          </StrictMode>,
        ),
      );
      unmount = () => root.unmount();
    }
    for (const action of sequence) {
      reference.view.send(action);
      const cell = host.querySelectorAll("td")[1];
      if (action.type === "select") cell.click();
      if (action.type === "beginEdit") press(cell, "Enter");
      if (action.type === "changeDraft") {
        const input = host.querySelector("textarea")!;
        input.value = action.text;
        input.dispatchEvent(new Event("input", { bubbles: true }));
        press(input, "Enter", true);
        press(input, "Escape", true);
        expect(host.querySelector("textarea")).toBe(input);
      }
      if (action.type === "commit")
        press(host.querySelector("textarea")!, "Enter");
      const expected = reference.view.getSnapshot();
      expect(editor.getState()).toEqual(reference.editor.getState());
      expect(view.getSnapshot().draft).toEqual(expected.draft);
      expect(view.getSnapshot().focus).toEqual(expected.focus);
    }
    unmount();
    expect(host.childElementCount).toBe(0);
    expect(view.send({ type: "beginEdit" })).toBe(true);
    view.dispose();
    reference.view.dispose();
    host.remove();
    reference.host.remove();
  },
);
it("preserves input, caret and stable record target on reorder and commits on blur", () => {
  const { editor, view, host } = setup();
  const unmount = mountGrid(host, editor, view);
  const writes = vi.fn(() => false);
  editor.registerCommand(SET_FIELD_COMMAND, writes);
  press(host.querySelector("td")!, "Enter");
  const input = host.querySelector("textarea")!;
  input.value = "Mint";
  input.dispatchEvent(new Event("input"));
  input.setSelectionRange(2, 2);
  view.send({ type: "sort", field: "item" });
  expect(document.activeElement).toBe(input);
  expect(input.selectionStart).toBe(2);
  expect(host.querySelectorAll("td")[1].firstChild).toBe(input);
  input.blur();
  expect(writes).toHaveBeenCalledExactlyOnceWith({
    id: "1",
    field: "item",
    value: "Mint",
  });
  expect(host.querySelectorAll("td")[1].textContent).toBe("Mint");
  unmount();
  view.dispose();
  host.remove();
});
it("detaches internal subscriptions under StrictMode on replace and unmount", () => {
  function track(editor: Editor) {
    const original = editor.subscribe;
    let count = 0;
    editor.subscribe = (listener) => {
      count++;
      const stop = original(listener);
      return () => {
        count--;
        stop();
      };
    };
    return () => count;
  }
  const a = setup(),
    b = setup();
  const listenersA = track(a.editor),
    listenersB = track(b.editor);
  const root = createRoot(a.host);
  const render = (editor: Editor) =>
    flushSync(() =>
      root.render(
        <StrictMode>
          <DattumProvider editor={editor}>
            <Grid />
          </DattumProvider>
        </StrictMode>,
      ),
    );
  render(a.editor);
  expect(listenersA()).toBe(1);
  render(b.editor);
  expect(listenersA()).toBe(0);
  expect(listenersB()).toBe(1);
  root.unmount();
  expect(listenersB()).toBe(0);
  for (const s of [a, b]) {
    s.host.remove();
    s.view.dispose();
  }
});
it("keeps the caret after same-character replacement and follows focused selection", () => {
  const { editor, view, host } = setup();
  const unmount = mountGrid(host, editor, view);
  const cells = host.querySelectorAll("td");
  cells[0].focus();
  editor.dispatchCommand(SELECT_CELL_COMMAND, { row: 1, column: 0 });
  expect(document.activeElement).toBe(cells[1]);
  editor.dispatchCommand(SET_FIELD_COMMAND, {
    id: "2",
    field: "item",
    value: "X",
  });
  for (let n = 0; n < 2; n++) {
    press(cells[1], "X");
    const input = host.querySelector("textarea")!;
    expect(input.selectionStart).toBe(1);
    input.select();
    press(input, "Escape");
  }
  unmount();
  view.dispose();
  host.remove();
});
it.each(["ctrlKey", "metaKey"])(
  "inserts LF with %s and Enter, preserving a text draft",
  (modifier) => {
    const { editor, view, host } = setup();
    const dispose = mountGrid(host, editor, view);
    try {
      view.send({ type: "beginEdit" });
      const input = host.querySelector("textarea")!;
      expect(input).toBeTruthy();
      input.setSelectionRange(1, 2);
      const enter = (isComposing: boolean) =>
        input.dispatchEvent(
          new KeyboardEvent("keydown", {
            key: "Enter",
            [modifier]: true,
            bubbles: true,
            cancelable: true,
            isComposing,
          }),
        );
      expect(enter(true)).toBe(true);
      expect(input.value).toBe("Tea");
      expect(enter(false)).toBe(false);
      expect(input.selectionStart).toBe(2);
      expect(view.getSnapshot().draft?.text).toBe("T\na");
      expect(view.getSnapshot().display.read({ row: 0, column: 0 })).toBe(
        "Tea",
      );
      press(input, "Escape");
      expect(view.getSnapshot().display.read({ row: 0, column: 0 })).toBe(
        "Tea",
      );
    } finally {
      dispose();
      view.dispose();
      host.remove();
    }
  },
);
it("removes sorting handlers without disposing a supplied presenter", () => {
  const { host, editor, view } = setup();
  const detach = mountGrid(host, editor, view);
  const button = host.querySelector("th button") as HTMLButtonElement;
  detach();
  button.click();
  expect(view.getSnapshot().sort).toBeUndefined();
  view.dispose();
  host.remove();
});
it("detached textarea events cannot commit to a remounted grid", () => {
  const { host, editor, view } = setup();
  const detach = mountGrid(host, editor, view);
  view.send({ type: "beginEdit" });
  const old = host.querySelector("textarea")!;
  detach();
  const cleanup = mountGrid(host, editor, view);
  old.value = "obsolete";
  old.dispatchEvent(new Event("input"));
  press(old, "Enter");
  expect(view.getSnapshot().draft?.text).toBe("Tea");
  cleanup();
  view.dispose();
  host.remove();
});
