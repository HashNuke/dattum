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
      th.querySelector<HTMLElement>(".dattam-size") ??
      th.appendChild(doc.createElement("span"));
    el.className = "dattam-size";
    el.tabIndex = 0;
    el.setAttribute("role", "separator");
    el.setAttribute("aria-label", "Resize " + target.axis + " " + target.label);
    el.setAttribute(
      "aria-orientation",
      target.axis === "row" ? "horizontal" : "vertical",
    );
    const [min, max] = bounds(target);
    el.setAttribute("aria-valuemin", String(min));
    el.setAttribute("aria-valuemax", String(max));
    el.setAttribute("aria-valuenow", String(clamp(target, target.size)));
    el.title = "Drag or use arrows to resize. Home or double-click resets.";
    targets.set(el, target);
  }
  function preview(e: PointerEvent) {
    if (!drag || drag.id !== e.pointerId) return;
    const { target, tip } = drag;
    const pos = target.axis === "row" ? e.clientY : e.clientX;
    drag.size = clamp(target, target.size + pos - drag.start);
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
      tip.className = "dattam-size-preview";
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
      if (!drag || e.pointerId !== drag.id) return;
      preview(e);
      const { size, target, start } = drag;
      const end = target.axis === "row" ? e.clientY : e.clientX;
      finish(start !== end && size !== Math.round(target.size));
    },
    { signal },
  );
  for (const name of ["pointercancel", "lostpointercapture"] as const)
    grid.addEventListener(
      name,
      (e) => {
        if (name === "lostpointercapture" && e.target !== grid) return;
        if (drag?.id === e.pointerId) stop();
      },
      { signal },
    );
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
      const [dec, inc] =
        target.axis === "row"
          ? ["ArrowUp", "ArrowDown"]
          : ["ArrowLeft", "ArrowRight"];
      if (e.key === "Home") {
        e.preventDefault();
        target.set(undefined);
      } else if (e.key === dec || e.key === inc) {
        e.preventDefault();
        target.set(clamp(target, target.size + (e.key === dec ? -8 : 8)));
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
  const resize = bindGridResize(grid);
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
    const head = grid.tHead!.rows[0];
    if (lastSheet !== sheet) {
      defaults = [];
      lastSheet = sheet;
    }
    const columns = Array.from(head.cells).slice(1);
    rerender = () => render(sheet, rowKey, columnKey, stored);
    const sized = prefs.columns.size || stored.some((x) => x !== undefined);
    function change(
      map: Map<string, number>,
      key: string,
      size: number | undefined,
    ) {
      if (size === undefined) map.delete(key);
      else map.set(key, size);
      rerender();
    }
    if (!sized || !defaults.length) {
      grid.style.width = "";
      head.cells[0].style.width = "";
      for (const th of columns) th.style.width = "";
      defaults = [];
    }
    const measure = () =>
      Array.from(head.cells, (th) => th.getBoundingClientRect().width || 150);
    if (sized && !defaults.length)
      defaults = measure().map((w, i) => w || (i ? 150 : 46));
    let width = defaults[0] ?? 0;
    if (width) head.cells[0].style.width = width + "px";
    columns.forEach((th, i) => {
      const key = columnKey(i);
      const size =
        prefs.columns.get(key) ?? stored[i] ?? defaults[i + 1] ?? 150;
      if (sized) {
        th.style.width = size + "px";
        width += size;
      }
    });
    if (sized) grid.style.width = width + "px";
    const measured = measure();
    columns.forEach((th, i) => {
      const key = columnKey(i);
      th.setAttribute("aria-label", th.textContent ?? key);
      const prior = prefs.columns.get(key);
      resize.handle(th, {
        axis: "column",
        preview(value) {
          if (!defaults.length && lastSheet === sheet) defaults = measured;
          change(prefs.columns, key, value ?? prior);
        },
        label: th.textContent ?? key,
        size: measured[i + 1],
        set(value) {
          if (!defaults.length && lastSheet === sheet) defaults = measured;
          change(prefs.columns, key, value);
        },
      });
    });
    Array.from(grid.tBodies[0].rows).forEach((tr, i) => {
      const key = rowKey(i),
        size = prefs.rows.get(key);
      tr.style.setProperty("--dattam-height", size ? size + "px" : "");
      const th = tr.cells[0];
      th.setAttribute("aria-label", th.textContent ?? key);
      resize.handle(th, {
        axis: "row",
        label: th.textContent ?? key,
        size: size ?? 36,
        preview: (value) => change(prefs.rows, key, value ?? size),
        set: (value) => change(prefs.rows, key, value),
      });
    });
  }
  // A responsive table can change its default header widths without a state change.
  const Observer = grid.ownerDocument.defaultView?.ResizeObserver;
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
