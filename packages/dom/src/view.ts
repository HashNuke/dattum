import { viewTools, type WorkbookPresenter } from "@dattam/core";

// The viewport scrolls in CSS pixels. The table, its sticky headers and the
// native editor scale together. Keep the screen position of a visible cell,
// even when zooming out would clamp the scroll position at the bottom edge.
function position(grid: HTMLTableElement, p: WorkbookPresenter) {
  const port = grid.parentElement!;
  const corner = grid.tHead!.rows[0].cells[0];
  function area() {
    const box = port.getBoundingClientRect(),
      header = corner.getBoundingClientRect();
    const scale = port.currentCSSZoom || 1;
    return {
      left: header.right,
      top: header.bottom,
      right: box.left + port.clientWidth * scale,
      bottom: box.top + port.clientHeight * scale,
      scale,
    };
  }
  function remember() {
    if (!port.clientWidth || !port.clientHeight) return;
    const box = area();
    const active = grid.querySelector<HTMLElement>('td[tabindex="0"]')!;
    const selected = active?.getBoundingClientRect();
    // If the user scrolled away, anchor to the first visible data cell.
    // A negative offset keeps a partially visible cell under the headings.
    const visible =
      selected &&
      selected.left >= box.left - 1 &&
      selected.top >= box.top - 1 &&
      selected.left < box.right &&
      selected.top < box.bottom;
    const target = visible
      ? active
      : grid.ownerDocument
          .elementFromPoint?.(box.left + 1, box.top + 1)
          ?.closest("td");
    if (!target || !grid.contains(target)) return;
    const before = target.getBoundingClientRect();
    const x = before.left - box.left,
      y = before.top - box.top;
    return () => {
      const next = area(),
        after = target.getBoundingClientRect();
      // Preserve the fraction hidden under a heading, leaving a hit target
      // even when a sliver of the old cell would round to zero pixels.
      const left = visible
        ? Math.max(0, Math.min(x, next.right - next.left - after.width))
        : Math.max(2 - after.width, (x * after.width) / before.width);
      const top = visible
        ? Math.max(0, Math.min(y, next.bottom - next.top - after.height))
        : Math.max(2 - after.height, (y * after.height) / before.height);
      port.scrollLeft += Math.round(
        (after.left - next.left - left) / next.scale,
      );
      port.scrollTop += Math.round((after.top - next.top - top) / next.scale);
    };
  }
  // Reuse the original offsets when moving through several levels. Otherwise
  // integer scrolling and clamping a cell to the edge introduce cumulative drift.
  let anchor: ReturnType<typeof remember>;
  let last: ReturnType<typeof p.getSnapshot>["band"] | undefined;
  let x = 0,
    y = 0;
  return (apply: () => void) => {
    if (
      !anchor ||
      p.getSnapshot().band !== last ||
      port.scrollLeft !== x ||
      port.scrollTop !== y
    )
      anchor = remember();
    apply();
    anchor?.();
    x = port.scrollLeft;
    y = port.scrollTop;
    last = p.getSnapshot().band;
  };
}

/**
 * Supply as the view option to mountWorksheet or WorksheetGrid to bind
 * viewTools(presenter). Import @dattam/dom/view.css after the base stylesheet.
 * Settings survive a remount. A host should unmount before disposing the presenter.
 * @example
 * ```ts
 * const view = viewTools(presenter);
 * const stop = mountWorksheet(host, { presenter, rows: 80, columns: 26,
 *   view: bindWorksheetView, menus: {bar: [view.group], commands: view.commands} });
 * ```
 */
export function bindWorksheetView(root: HTMLElement, p: WorkbookPresenter) {
  const grid = root.querySelector("table")!;
  const field = root.querySelector<HTMLTextAreaElement>(
    ".dattam-value-bar textarea",
  )!;
  const doc = grid.ownerDocument;
  const model = viewTools(p);
  const adjust = position(grid, p);
  function bar() {
    if (model.getSnapshot().formulaBar) {
      delete root.dataset.hiddenBar;
      return;
    }
    const mode = p.getSnapshot().mode;
    if (doc.activeElement === field) {
      const target =
        mode === "edit"
          ? grid.querySelector("textarea")
          : grid.querySelector<HTMLElement>('td[tabindex="0"]');
      target?.focus({ preventScroll: true });
    }
    if (root.dataset.hiddenBar !== mode) root.dataset.hiddenBar = mode;
  }
  function update() {
    // Cancel any gesture referring to the previous screen geometry and close
    // open menus whose check marks no longer describe the current view.
    grid.dispatchEvent(new doc.defaultView!.Event("dattamview"));
    adjust(() => {
      const { zoom, gridlines } = model.getSnapshot();
      grid.style.zoom = zoom === 100 ? "" : String(zoom / 100);
      root.toggleAttribute("data-no-gridlines", !gridlines);
      bar();
    });
  }
  update();
  const detach = model.subscribe(update),
    stop = p.subscribe(bar);
  return () => {
    detach();
    stop();
  };
}
