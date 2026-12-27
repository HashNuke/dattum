import type { WorkbookPresenter } from "@dattum/core";

// Native focus treats a cell behind sticky headings as visible. Measure
// against the actual corner after focusing, including a zoomed viewport.
export function focusTarget(
  p: WorkbookPresenter,
  cell: HTMLElement | null,
  preserve = false,
) {
  const { wholeColumns, wholeRows } = p.getSnapshot();
  const preventScroll = preserve || wholeColumns || wholeRows;
  cell?.focus({ preventScroll });
  if (!preventScroll && cell?.tagName === "TD") reveal(cell);
  return cell;
}

// Keep the moving edge visible without pulling a scrolled header back to
// the row that happened to have keyboard focus.
export function reveal(target: Element, axis?: "row" | "column") {
  const viewport = target.closest(".dattum-viewport");
  if (!viewport?.clientWidth) return;
  const cell = target.getBoundingClientRect();
  const bounds = viewport.getBoundingClientRect();
  const corner = viewport.querySelector("thead th")?.getBoundingClientRect();
  if (!corner) return;
  if (axis !== "row")
    viewport.scrollLeft += Math.min(
      Math.floor(cell.left - corner.right),
      Math.max(0, Math.ceil(cell.right - bounds.left - viewport.clientWidth)),
    );
  if (axis !== "column")
    viewport.scrollTop += Math.min(
      Math.floor(cell.top - corner.bottom),
      Math.max(0, Math.ceil(cell.bottom - bounds.top - viewport.clientHeight)),
    );
}
