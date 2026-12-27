// @vitest-environment jsdom
import { it, expect } from "vitest";
import { createDataGrid, createGridPresenter } from "@dattam/core";
import { bindGridResize, mountGrid } from "@dattam/dom";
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
it("does not clamp a host-sized column on a click without dragging", () => {
  const grid = document.body.appendChild(document.createElement("table"));
  const resize = bindGridResize(grid);
  try {
    const th = grid
      .createTHead()
      .insertRow()
      .appendChild(document.createElement("th"));
    let stored: number | undefined;
    resize.handle(th, {
      axis: "column",
      label: "X",
      size: 1100,
      set: (value) => {
        stored = value;
      },
    });
    for (const type of ["pointerdown", "pointerup"])
      th.firstElementChild!.dispatchEvent(
        new PointerEvent(type, {
          bubbles: true,
          pointerId: 3,
          isPrimary: true,
          clientX: 104,
        }),
      );
    expect(stored).toBeUndefined();
  } finally {
    resize.dispose();
    grid.remove();
  }
});
it.each([1, -1, 3, -3])(
  "rounds a %i px drag symmetrically at double zoom without currentCSSZoom",
  (delta) => {
    const grid = document.body.appendChild(document.createElement("table"));
    const resize = bindGridResize(grid);
    grid.style.zoom = "2";
    Object.defineProperty(grid, "currentCSSZoom", { value: undefined });
    try {
      const th = grid
        .createTHead()
        .insertRow()
        .appendChild(document.createElement("th"));
      let size: number | undefined;
      resize.handle(th, {
        axis: "column",
        label: "X",
        size: 110,
        set: (value) => {
          size = value;
        },
      });
      for (const [type, x] of [
        ["pointerdown", 104],
        ["pointerup", 104 + delta],
      ] as const)
        th.firstElementChild!.dispatchEvent(
          new PointerEvent(type, {
            bubbles: true,
            pointerId: 3,
            isPrimary: true,
            clientX: x,
          }),
        );
      expect(size).toBe(
        110 + Math.sign(delta) * Math.round(Math.abs(delta) / 2),
      );
    } finally {
      resize.dispose();
      grid.remove();
    }
  },
);

it("cancels the active resize if its pointer leaves the grid before capture", () => {
  const grid = document.body.appendChild(document.createElement("table"));
  const resize = bindGridResize(grid);
  const th = grid
    .createTHead()
    .insertRow()
    .appendChild(document.createElement("th"));
  let saved: number | undefined;
  try {
    resize.handle(th, {
      axis: "column",
      label: "X",
      size: 96,
      set(value) {
        saved = value;
      },
    });
    const send = (el: EventTarget, type: string, pointerId: number, x = 100) =>
      el.dispatchEvent(
        new PointerEvent(type, {
          bubbles: true,
          isPrimary: true,
          pointerId,
          clientX: x,
        }),
      );
    const handle = th.firstElementChild!;
    send(handle, "pointerdown", 7);
    send(document, "pointercancel", 8);
    expect(handle.hasAttribute("data-dragging")).toBe(true);
    send(document, "pointercancel", 7);
    expect(handle.hasAttribute("data-dragging")).toBe(false);
    expect(document.querySelector(".dattam-size-preview")).toBeNull();
    send(document, "pointerup", 7, 140);
    expect(saved).toBeUndefined();
    send(handle, "pointerdown", 8);
    send(document, "pointerup", 8, 108);
    expect(saved).toBe(104);
  } finally {
    resize.dispose();
    grid.remove();
  }
});

it("observes pointer capture loss at the grid inside a shadow root", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const grid = host
    .attachShadow({ mode: "open" })
    .appendChild(document.createElement("table"));
  const resize = bindGridResize(grid);
  const th = grid
    .createTHead()
    .insertRow()
    .appendChild(document.createElement("th"));
  let saved: number | undefined;
  try {
    resize.handle(th, {
      axis: "column",
      label: "X",
      size: 96,
      set(value) {
        saved = value;
      },
    });
    const send = (el: EventTarget, type: string, x = 10) =>
      el.dispatchEvent(
        new PointerEvent(type, {
          bubbles: true,
          composed: true,
          isPrimary: true,
          pointerId: 3,
          clientX: x,
        }),
      );
    const handle = th.firstElementChild!;
    send(handle, "pointerdown");
    send(grid, "lostpointercapture");
    send(document, "pointerup", 100);
    expect(saved).toBeUndefined();
    expect(handle.hasAttribute("data-dragging")).toBe(false);
  } finally {
    resize.dispose();
    host.remove();
  }
});
