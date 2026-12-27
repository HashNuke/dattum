import type { DirtyTracker } from "@dattum/core";

/** Optional host plugin. Only inspect the cells currently painted by a bounded view. */
export function bindDirtyMarkers(
  host: HTMLElement,
  tracker: Pick<DirtyTracker, "hasCell" | "subscribe">,
) {
  // A virtual table can recycle an element for a different position. Restore
  // an existing description only if the host hasn't already replaced it.
  const descriptions = new WeakMap<
    HTMLElement,
    { prior: string | null; marker: string }
  >();
  function decorate(td: HTMLElement, dirty: boolean) {
    const value = td.getAttribute("aria-description");
    const prior = descriptions.get(td);
    td.toggleAttribute("data-dirty", dirty);
    if (dirty) {
      if (prior?.marker === value) return;
      const marker = (value ? value + ". " : "") + "Changed since baseline";
      descriptions.set(td, { prior: value, marker });
      td.setAttribute("aria-description", marker);
    } else if (prior) {
      if (prior.marker === value) {
        if (prior.prior === null) td.removeAttribute("aria-description");
        else td.setAttribute("aria-description", prior.prior);
      }
      descriptions.delete(td);
    }
  }
  function paint() {
    for (const td of host.querySelectorAll<HTMLElement>(".dattam td")) {
      const { id, field, row, column } = td.dataset;
      const dirty =
        id && field
          ? tracker.hasCell({ id, field })
          : row !== undefined &&
            column !== undefined &&
            tracker.hasCell({
              row: Number(row),
              column: Number(column),
              sheetId: td.closest<HTMLElement>("table")?.dataset.sheetId,
            });
      decorate(td, dirty);
    }
  }
  const observer = new MutationObserver(paint);
  observer.observe(host, {
    subtree: true,
    childList: true,
    attributeFilter: [
      "data-sheet-id",
      "data-row",
      "data-column",
      "data-id",
      "data-field",
    ],
  });
  const stop = tracker.subscribe(paint);
  paint();
  return () => {
    observer.disconnect();
    stop();
    host
      .querySelectorAll<HTMLElement>("td[data-dirty]")
      .forEach((node) => decorate(node, false));
  };
}
