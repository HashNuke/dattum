/**
 * Bind primary mouse and pen drags to a grid. Read logical coordinates before
 * moving focus, since rendering a selection can recycle the entire table body.
 * Supply advance for paged projections. Return true while the logical window can move.
 * Touch keeps native panning. Return cleanup for unmount or a sheet change.
 */
export function bindRangeDrag<T>(
  grid: HTMLTableElement,
  read: (cell: HTMLTableCellElement) => T,
  select: (target: T, extend: boolean) => void,
  advance?: (rows: number, columns: number) => boolean,
) {
  const doc = grid.ownerDocument,
    win = doc.defaultView!;
  const events = new win.AbortController();
  const signal = events.signal;
  grid.ariaMultiSelectable = "true";
  let gesture:
    | {
        id: number;
        x: number;
        y: number;
        anchor: T;
        shift: boolean;
        dragging: boolean;
      }
    | undefined;
  let frame = 0,
    suppress: number | undefined;
  function stop() {
    const current = gesture;
    gesture = undefined;
    if (frame) win.cancelAnimationFrame(frame);
    frame = 0;
    if (current?.dragging) {
      suppress = current.id;
      if (grid.hasPointerCapture?.(current.id))
        grid.releasePointerCapture(current.id);
    }
  }
  function hit() {
    frame = 0;
    if (!gesture?.dragging) return;
    const { x, y } = gesture;
    const viewport =
      grid.closest<HTMLElement>(".dattam-viewport") ?? grid.parentElement!;
    const box = viewport.getBoundingClientRect();
    const body = grid.tBodies[0];
    if (!body?.rows.length) return;
    const bounds = body.getBoundingClientRect();
    const left = Math.max(
      0,
      box.left,
      body.rows[0].cells[0].getBoundingClientRect().right,
    );
    const top = Math.max(
      0,
      box.top,
      grid.tHead?.getBoundingClientRect().top ?? 0,
      grid.tHead?.rows[0].cells[0].getBoundingClientRect().bottom ?? 0,
    );
    const right = Math.min(
      win.innerWidth,
      box.left + viewport.clientWidth,
      bounds.right,
    );
    const bottom = Math.min(
      win.innerHeight,
      box.top + viewport.clientHeight,
      bounds.bottom,
    );
    if (left >= right || top >= bottom) return;
    const target = doc
      .elementFromPoint(
        Math.max(left + 1, Math.min(x, right - 2)),
        Math.max(top + 1, Math.min(y, bottom - 2)),
      )
      ?.closest("td");
    if (target && body.contains(target)) select(read(target), true);
    if (!gesture) return;
    const speed = (v: number, min: number, max: number) =>
      v < min + 14 ? -18 : v > max - 14 ? 18 : 0;
    const dx = speed(x, left, right),
      dy = speed(y, top, bottom);
    if (dx || dy) {
      const { scrollTop, scrollLeft } = viewport;
      viewport.scrollTop += dy;
      viewport.scrollLeft += dx;
      // A bounded projection has no scrollbar beyond the final mounted cell.
      const rows =
        scrollTop === viewport.scrollTop && (y < top || y >= bottom)
          ? Math.sign(dy)
          : 0;
      const columns =
        scrollLeft === viewport.scrollLeft && (x < left || x >= right)
          ? Math.sign(dx)
          : 0;
      const moved = (rows || columns) && advance?.(rows, columns);
      if (
        gesture &&
        (moved ||
          scrollTop !== viewport.scrollTop ||
          scrollLeft !== viewport.scrollLeft)
      )
        frame = win.requestAnimationFrame(hit);
    }
  }
  doc.addEventListener(
    "pointerdown",
    (e) => {
      if (gesture && gesture.id !== e.pointerId) return;
      stop();
      if (suppress === e.pointerId) suppress = undefined;
      if (e.button !== 0 || !e.isPrimary || e.pointerType === "touch") return;
      const td = e.target as HTMLTableCellElement;
      if (td.tagName !== "TD" || td.closest("table") !== grid) return;
      gesture = {
        id: e.pointerId,
        x: e.clientX,
        y: e.clientY,
        anchor: read(td),
        shift: e.shiftKey,
        dragging: false,
      };
    },
    { signal, capture: true },
  );
  doc.addEventListener(
    "pointermove",
    (e) => {
      if (!gesture || gesture.id !== e.pointerId) return;
      if (!(e.buttons & 1)) {
        stop();
        return;
      }
      if (!gesture.dragging) {
        if (Math.hypot(e.clientX - gesture.x, e.clientY - gesture.y) < 4)
          return;
        grid.setPointerCapture?.(e.pointerId);
        gesture.dragging = true;
        select(gesture.anchor, gesture.shift);
      }
      if (!gesture) return;
      gesture.x = e.clientX;
      gesture.y = e.clientY;
      if (frame) win.cancelAnimationFrame(frame);
      hit();
    },
    { signal },
  );
  for (const name of [
    "pointerup",
    "pointercancel",
    "lostpointercapture",
  ] as const)
    doc.addEventListener(
      name,
      (e) => {
        if (name === "lostpointercapture" && e.target !== grid) return;
        if (gesture?.id === e.pointerId) stop();
      },
      { signal },
    );
  grid.addEventListener("dattamview", stop, { signal });
  win.addEventListener("blur", stop, { signal });
  doc.addEventListener(
    "keydown",
    (e) => {
      if (e.key === "Escape") stop();
    },
    { signal },
  );
  grid.addEventListener(
    "click",
    (e) => {
      if (
        suppress !== undefined &&
        e.detail &&
        (!("pointerId" in e) || e.pointerId === suppress)
      ) {
        e.preventDefault();
        e.stopImmediatePropagation();
      }
    },
    { signal, capture: true },
  );
  return () => {
    stop();
    events.abort();
  };
}
