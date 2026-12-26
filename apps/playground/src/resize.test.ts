// @vitest-environment jsdom
import { it, expect } from "vitest";
import { createDataGrid, createGridPresenter } from "@dattam/core";
import { mountGrid } from "@dattam/dom";
it("resizes by identity without moving selection and restores defaults on Home", () => {
  const editor = createDataGrid({
    columns: [{ field: "x", title: "X" }],
    rows: [
      { id: "b", x: "B" },
      { id: "a", x: "A" },
    ],
  });
  const view = createGridPresenter(editor);
  const host = document.createElement("div");
  const dispose = mountGrid(host, editor, view);
  try {
    const rows = host.querySelectorAll("tbody tr");
    const resize = (index: number, key: string) => {
      const handle = rows[index].querySelector('[role="separator"]');
      expect(handle).toBeTruthy();
      handle!.dispatchEvent(
        new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }),
      );
    };
    const initial = editor.getState();
    resize(0, "ArrowDown");
    expect(editor.getState()).toBe(initial);
    expect(rows[0].getAttribute("style")).toContain("44px");
    view.send({ type: "sort", field: "x" });
    expect(rows[0].getAttribute("style") ?? "").not.toContain("44px");
    expect(rows[1].getAttribute("style")).toContain("44px");
    resize(1, "Home");
    expect(rows[1].getAttribute("style") ?? "").not.toContain("44px");
  } finally {
    dispose();
    view.dispose();
  }
});
