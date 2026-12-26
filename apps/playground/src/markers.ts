import type { DirtyTracker } from "@dattam/core";

/** Optional host plugin. Only inspect the cells currently painted by a bounded view. */
export function bindDirtyMarkers(host: HTMLElement, tracker: DirtyTracker) {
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
      td.toggleAttribute("data-dirty", dirty);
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
      .querySelectorAll("td[data-dirty]")
      .forEach((node) => node.removeAttribute("data-dirty"));
  };
}
