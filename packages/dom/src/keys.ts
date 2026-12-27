// Row and column deltas are shared by the grid, draft, resize handles
// and menus. Ignore unrelated keys, including inherited property names.
const arrows: Record<string, [number, number]> = {
  arrowup: [-1, 0],
  arrowdown: [1, 0],
  arrowleft: [0, -1],
  arrowright: [0, 1],
};
export function arrowDelta(key: string) {
  const name = key.toLowerCase();
  return Object.hasOwn(arrows, name) ? arrows[name] : undefined;
}

// Home and End reach the boundaries. Arrow navigation wraps within the
// current command strip or popup, skipping noninteractive separators.
export function actionTarget(
  items: HTMLButtonElement[],
  index: number,
  key: string,
  step?: number,
) {
  if (key === "Home") return items[0];
  if (key === "End") return items.at(-1);
  if (step) return items[(index + step + items.length) % items.length];
}
