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
