// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
} from "@dattum/core";
import { mountWorksheet, bindGridResize, bindRangeDrag } from "@dattum/dom";

function pointer(type: string, pointerId = 6, clientX = 5) {
  return new PointerEvent(type, {
    bubbles: true,
    composed: true,
    cancelable: true,
    pointerType: "mouse",
    pointerId,
    isPrimary: true,
    clientX,
    buttons: 1,
    button: 0,
  });
}

it("does not extend the previous selection after its grid loses capture during replacement", () => {
  const grid = document.body.appendChild(document.createElement("table"));
  const cell = grid.createTBody().insertRow().insertCell();
  const select = vi.fn();
  grid.setPointerCapture = vi.fn();
  const read = vi.fn(() => 1);
  const stop = bindRangeDrag(grid, read, select);
  try {
    cell.dispatchEvent(pointer("pointerdown"));
    expect(read).toHaveBeenCalledOnce();
    // When the old element leaves the document, capture loss no longer bubbles to it.
    grid.remove();
    grid.dispatchEvent(pointer("lostpointercapture"));
    document.body.append(grid);
    document.dispatchEvent(pointer("pointermove", 6, 40));
    expect(select).not.toHaveBeenCalled();
  } finally {
    stop();
    grid.remove();
  }
});

it.each([
  "dattumview",
  "lostpointercapture",
  "pointercancel",
  "blur",
  "Escape",
])(
  "cancels the active resize on %s and ignores its late pointerup",
  (event) => {
    const grid = document.body.appendChild(document.createElement("table"));
    const header = grid
      .createTHead()
      .insertRow()
      .appendChild(document.createElement("th"));
    const { handle, dispose } = bindGridResize(grid);
    const set = vi.fn();
    try {
      handle(header, { axis: "column", label: "A", size: 100, set });
      const resize = header.firstElementChild!;
      resize.dispatchEvent(pointer("pointerdown"));
      grid.dispatchEvent(pointer("lostpointercapture", 7));
      expect(resize.hasAttribute("data-dragging")).toBe(true);
      if (event === "Escape") {
        const escape = new KeyboardEvent("keydown", {
          key: event,
          cancelable: true,
          bubbles: true,
        });
        document.dispatchEvent(escape);
        expect(escape.defaultPrevented).toBe(true);
      } else if (event === "blur") window.dispatchEvent(new Event("blur"));
      else grid.dispatchEvent(pointer(event));
      expect(resize.hasAttribute("data-dragging")).toBe(false);
      document.dispatchEvent(pointer("pointerup", 6, 80));
      expect(set).not.toHaveBeenCalled();
    } finally {
      dispose();
      grid.remove();
    }
  },
);

it.each(["capture at document", "move", "release"])(
  "cancels a resize on a detached grid at %s",
  (action) => {
    const grid = document.body.appendChild(document.createElement("table"));
    const header = grid
      .createTHead()
      .insertRow()
      .appendChild(document.createElement("th"));
    const { handle, dispose } = bindGridResize(grid);
    const set = vi.fn();
    grid.setPointerCapture = vi.fn();
    try {
      handle(header, { axis: "column", label: "A", size: 100, set });
      const resize = header.firstElementChild!;
      resize.dispatchEvent(pointer("pointerdown"));
      document.dispatchEvent(pointer("pointermove", 6, 40));
      grid.remove();
      const type =
        action === "capture at document"
          ? "lostpointercapture"
          : action === "move"
            ? "pointermove"
            : "pointerup";
      document.dispatchEvent(pointer(type, 6, 56));
      document.body.append(grid);
      expect(resize.hasAttribute("data-dragging")).toBe(false);
      document.dispatchEvent(pointer("pointerup", 6, 80));
      expect(set).not.toHaveBeenCalled();
    } finally {
      dispose();
      grid.remove();
    }
  },
);

it("ends a resize before the same mounted grid renders another sheet", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const presenter = createWorkbookPresenter(
    createWorkbookEditor(
      createWorkbook([
        { id: "a", name: "A" },
        { id: "b", name: "B" },
      ]),
    ),
  );
  const unmount = mountWorksheet(host, { presenter, rows: 2, columns: 2 });
  try {
    const resize = host.querySelector('thead [role="separator"]')!;
    resize.dispatchEvent(pointer("pointerdown"));
    expect(document.querySelector(".dattum-size-preview")).toBeTruthy();
    presenter.activate("b");
    expect(document.querySelector(".dattum-size-preview")).toBeNull();
    document.dispatchEvent(pointer("pointerup", 6, 80));
    presenter.activate("a");
    expect(
      host
        .querySelector('thead [role="separator"]')
        ?.getAttribute("aria-valuenow"),
    ).toBe(resize.getAttribute("aria-valuenow"));
  } finally {
    unmount();
    presenter.dispose();
    host.remove();
  }
});

it("does not start dragging a previous sheet's cell in the newly active sheet", () => {
  const host = document.body.appendChild(document.createElement("div"));
  const presenter = createWorkbookPresenter(
    createWorkbookEditor(
      createWorkbook([
        { id: "a", name: "A" },
        { id: "b", name: "B" },
      ]),
    ),
  );
  const unmount = mountWorksheet(host, { presenter, rows: 2, columns: 2 });
  try {
    host.querySelector("table")!.setPointerCapture = vi.fn();
    host.querySelectorAll("td")[1].dispatchEvent(pointer("pointerdown"));
    presenter.activate("b");
    document.dispatchEvent(pointer("pointermove", 6, 40));
    document.dispatchEvent(pointer("pointerup", 6, 40));
    expect(presenter.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  } finally {
    unmount();
    presenter.dispose();
    host.remove();
  }
});

it("discards a queued resize preview when the grid leaves its document", () => {
  const grid = document.body.appendChild(document.createElement("table"));
  const header = grid
    .createTHead()
    .insertRow()
    .appendChild(document.createElement("th"));
  const { handle, dispose } = bindGridResize(grid);
  const preview = vi.fn();
  grid.setPointerCapture = vi.fn();
  const frames = vi
    .spyOn(window, "requestAnimationFrame")
    .mockImplementation(() => 1);
  try {
    handle(header, {
      axis: "column",
      label: "A",
      size: 100,
      preview,
      set: vi.fn(),
    });
    header.firstElementChild!.dispatchEvent(pointer("pointerdown"));
    document.dispatchEvent(pointer("pointermove", 6, 40));
    grid.remove();
    frames.mock.calls[0][0](10);
    expect(preview).not.toHaveBeenCalled();
    expect(document.querySelector(".dattum-size-preview")).toBeNull();
  } finally {
    frames.mockRestore();
    dispose();
    grid.remove();
  }
});
