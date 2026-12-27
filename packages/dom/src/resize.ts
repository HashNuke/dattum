import { arrowDelta } from "./keys.js";
/** A view-owned size preference. Undefined restores the original header size. */
export type ResizeTarget = {
  axis: "row" | "column";
  label: string;
  size: number;
  /** Apply provisional view geometry. Undefined restores the pre-drag value on cancel. A successful set replaces the preview. */
  preview?: (size: number | undefined) => void;
  /** Set a clamped pixel size, or reset. */
  set: (size: number | undefined) => void;
};

/**
 * Attach keyboard and pointer resizing to a grid. Call handle after rendering
 * each visible header. Targets must use stable identities during a drag.
 * Home or double-click resets. Escape cancels the preview without a write.
 */
export function bindGridResize(grid: HTMLTableElement) {
  const doc = grid.ownerDocument,
    win = doc.defaultView!;
  const events = new win.AbortController();
  const signal = events.signal;
  const targets = new WeakMap<EventTarget, ResizeTarget>();
  let drag:
    | {
        id: number;
        target: ResizeTarget;
        start: number;
        size: number;
        tip: HTMLElement;
        handle: HTMLElement;
        frame?: number;
        applied?: number;
      }
    | undefined;
  const bounds = (target: ResizeTarget) =>
    target.axis === "row" ? [24, 480] : [60, 1000];
  function clamp(target: ResizeTarget, size: number) {
    const [min, max] = bounds(target);
    return Math.max(min, Math.min(max, Math.round(size)));
  }
  function stop() {
    finish(false);
  }
  function finish(commit: boolean) {
    const current = drag;
    drag = undefined;
    if (!current) return;
    if (current.frame !== undefined) win.cancelAnimationFrame(current.frame);
    current.handle.removeAttribute("data-dragging");
    current.tip.remove();
    if (grid.hasPointerCapture?.(current.id))
      grid.releasePointerCapture(current.id);
    if (commit) current.target.set(current.size);
    else if (current.applied !== undefined) current.target.preview?.(undefined);
  }
  function handle(th: HTMLTableCellElement, target: ResizeTarget) {
    const el =
      th.querySelector<HTMLElement>(".dattum-size") ??
      th.appendChild(doc.createElement("span"));
    el.className = "dattum-size";
    el.tabIndex = 0;
    el.role = "separator";
    el.ariaLabel = "Resize " + target.axis + " " + target.label;
    el.ariaOrientation = target.axis === "row" ? "horizontal" : "vertical";
    const [min, max] = bounds(target);
    el.ariaValueMin = String(min);
    el.ariaValueMax = String(max);
    el.ariaValueNow = String(clamp(target, target.size));
    el.title = "Drag or use arrows to resize. Home or double-click resets.";
    targets.set(el, target);
  }
  function preview(e: PointerEvent) {
    if (!drag || drag.id !== e.pointerId) return;
    const { target, tip } = drag;
    const pos = target.axis === "row" ? e.clientY : e.clientX;
    // Pointer deltas are in screen pixels. Store the unzoomed size so
    // changing worksheet zoom cannot compound a manual resize.
    const delta =
      (pos - drag.start) /
      (grid.currentCSSZoom || Number(grid.style.zoom) || 1);
    drag.size =
      pos === drag.start
        ? Math.round(target.size)
        : clamp(
            target,
            Math.round(target.size) +
              Math.sign(delta) * Math.round(Math.abs(delta)),
          );
    tip.style.left =
      Math.max(0, Math.min(win.innerWidth - 100, e.clientX + 10)) + "px";
    tip.style.top =
      Math.max(0, Math.min(win.innerHeight - 38, e.clientY + 10)) + "px";
    tip.textContent = drag.size + " px";
    if (
      target.preview &&
      drag.frame === undefined &&
      drag.size !== (drag.applied ?? Math.round(target.size))
    ) {
      const current = drag;
      current.frame = win.requestAnimationFrame(() => {
        current.frame = undefined;
        if (current !== drag) return;
        current.applied = current.size;
        target.preview?.(current.size);
      });
    }
  }
  grid.addEventListener(
    "pointerdown",
    (e) => {
      const target = targets.get(e.target!);
      if (!target || drag || !e.isPrimary || e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      const tip = doc.createElement("div");
      tip.className = "dattum-size-preview";
      doc.body.append(tip);

      const handle = e.target as HTMLElement;
      handle.dataset.dragging = "";
      drag = {
        handle,
        target,
        id: e.pointerId,
        tip,
        start: target.axis === "row" ? e.clientY : e.clientX,
        size: target.size,
      };
      preview(e);
    },
    { signal },
  );
  doc.addEventListener(
    "pointermove",
    (e) => {
      if (drag?.id !== e.pointerId) return;
      if (!grid.hasPointerCapture?.(e.pointerId))
        grid.setPointerCapture?.(e.pointerId);
      preview(e);
    },
    { signal },
  );
  doc.addEventListener(
    "pointerup",
    (e) => {
      if (drag?.id !== e.pointerId) return;
      preview(e);
      finish(drag.size !== Math.round(drag.target.size));
    },
    { signal },
  );
  // Cancellation can land outside the table before capture. Observe lost
  // capture on the grid itself so a shadow host cannot retarget the event.
  for (const name of ["pointercancel", "lostpointercapture"] as const) {
    const target = name === "pointercancel" ? doc : grid;
    target.addEventListener(
      name,
      (e) => {
        if (name === "lostpointercapture" && e.target !== grid) return;
        if (drag?.id === (e as PointerEvent).pointerId) stop();
      },
      { signal },
    );
  }
  grid.addEventListener("dattumview", stop, { signal });
  win.addEventListener("blur", stop, { signal });
  doc.addEventListener(
    "keydown",
    (e) => {
      if (e.key === "Escape" && drag) {
        e.preventDefault();
        e.stopPropagation();
        stop();
        return;
      }
    },
    { signal, capture: true },
  );
  grid.addEventListener(
    "keydown",
    (e) => {
      const target = targets.get(e.target!);
      if (!target) return;
      e.stopPropagation();
      const step = arrowDelta(e.key)?.[target.axis === "row" ? 0 : 1];
      if (e.key === "Home") {
        e.preventDefault();
        target.set(undefined);
      } else if (step) {
        e.preventDefault();
        target.set(clamp(target, target.size + 8 * step));
      }
    },
    { signal, capture: true },
  );
  grid.addEventListener(
    "dblclick",
    (e) => targets.get(e.target!)?.set(undefined),
    { signal },
  );
  return {
    /** Install or refresh the separator for a mounted header. */
    handle,
    /** Cancel any pending preview and remove event listeners before unmount. */
    dispose() {
      stop();
      events.abort();
    },
  };
}

type Preferences = { rows: Map<string, number>; columns: Map<string, number> };
const views = new WeakMap<object, Map<string, Preferences>>();
// Resolve record keys on each redraw. Keep overrides across host remounts,
// but allow garbage collection when the owning view goes away.
export function sizeTable(grid: HTMLTableElement, owner: object) {
  const resize = bindGridResize(grid),
    win = grid.ownerDocument.defaultView!;
  const sheets = views.get(owner) ?? new Map<string, Preferences>();
  views.set(owner, sheets);
  let defaults: number[] = [];
  let lastSheet: string | undefined;
  let rerender: () => void;
  function render(
    sheet: string,
    rowKey: (i: number) => string,
    columnKey: (i: number) => string,
    stored: readonly (number | undefined)[] = [],
  ) {
    const prefs = sheets.get(sheet) ?? {
      rows: new Map<string, number>(),
      columns: new Map<string, number>(),
    };
    sheets.set(sheet, prefs);
    const headers = Array.from(grid.tHead!.rows[0].cells);
    rerender = () => render(sheet, rowKey, columnKey, stored);
    const css = win.getComputedStyle(grid);
    const rowHeight = parseFloat(css.getPropertyValue("--dattum-height")) || 36;
    // A fill-width grid distributes any spare space. Pin its measured
    // corner and sibling widths on the first resize. Compact sheets size
    // to their headings, so let CSS recalculate every unmodified width.
    const pin =
      !css.getPropertyValue("--dattum-gutter") &&
      (prefs.columns.size || stored.some(Boolean));
    const measure = () =>
      headers.map((th) => parseFloat(win.getComputedStyle(th).width) || 150);
    if (!pin) defaults = [];
    else if (lastSheet !== sheet || defaults.length !== headers.length) {
      grid.style.width = "";
      for (const th of headers) th.style.width = "";
      defaults = measure();
      lastSheet = sheet;
    }
    let width = 0;
    headers.forEach((th, i) => {
      const size = i
        ? (prefs.columns.get(columnKey(i - 1)) ?? stored[i - 1] ?? defaults[i])
        : defaults[0];
      th.style.width = size ? size + "px" : "";
      width += size ?? 0;
    });
    grid.style.width = pin ? width + "px" : "";
    // Computed widths retain fractional CSS pixels before zoom.
    const measured = measure();
    function bind(
      th: HTMLTableCellElement,
      axis: "row" | "column",
      key: string,
      size: number,
    ) {
      const label = th.textContent ?? key;
      th.ariaLabel = label;
      const map = axis === "row" ? prefs.rows : prefs.columns;
      const prior = map.get(key);
      function set(value?: number) {
        if (value === undefined) map.delete(key);
        else map.set(key, value);
        rerender();
      }
      resize.handle(th, {
        axis,
        label,
        size,
        set,
        preview: (value) => set(value ?? prior),
      });
    }
    headers.forEach((th, i) => {
      if (i) bind(th, "column", columnKey(i - 1), measured[i]);
    });
    Array.from(grid.tBodies[0].rows).forEach((tr, i) => {
      const key = rowKey(i),
        size = prefs.rows.get(key);
      tr.style.setProperty("--dattum-height", size ? size + "px" : "");
      bind(tr.cells[0], "row", key, size ?? rowHeight);
    });
  }
  // A responsive table can change its default header widths without a state change.
  const Observer = win.ResizeObserver;
  const observer = Observer ? new Observer(() => rerender?.()) : undefined;
  observer?.observe(grid);
  return {
    render,
    /** Cancel any pending preview and remove event listeners before unmount. */
    dispose() {
      observer?.disconnect();
      resize.dispose();
    },
  };
}
