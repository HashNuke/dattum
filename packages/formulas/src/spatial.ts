import type { Area } from "./references.js";

export function intersects(a: Area, b: Area) {
  return (
    a.sheetId === b.sheetId &&
    a.left <= b.right &&
    a.right >= b.left &&
    a.top <= b.bottom &&
    a.bottom >= b.top
  );
}
type Node<T> = { area: Area; items?: T[]; children?: Node<T>[] };
function pack<T extends { area: Area }, U>(
  list: T[],
  wrap: (group: T[]) => Omit<Node<U>, "area">,
) {
  const result: Node<U>[] = [];
  for (let i = 0; i < list.length; i += 16) {
    const group = list.slice(i, i + 16),
      area = { ...group[0].area };
    for (const { area: a } of group) {
      area.left = Math.min(a.left, area.left);
      area.right = Math.max(a.right, area.right);
      area.top = Math.min(a.top, area.top);
      area.bottom = Math.max(a.bottom, area.bottom);
    }
    result.push({ area, ...wrap(group) });
  }
  return result;
}
/** Immutable packed bounding boxes, partitioned by sheet. Full columns stay
 * single spans. Break ties between identical top-left corners with an optional comparator.
 */
export function spatial<T extends { area: Area }>(
  items: Iterable<T>,
  tieBreak?: (a: T, b: T) => number,
) {
  const sheets = new Map<string, T[]>(),
    trees = new Map<string, Node<T>>();
  for (const item of items) {
    const id = item.area.sheetId;
    const list = sheets.get(id) ?? [];
    list.push(item);
    sheets.set(id, list);
  }
  for (const [id, list] of sheets) {
    list.sort(
      (a, b) =>
        a.area.left - b.area.left ||
        a.area.top - b.area.top ||
        (tieBreak?.(a, b) ?? 0),
    );
    let level = pack<T, T>(list, (items) => ({ items }));
    while (level.length > 1)
      level = pack<Node<T>, T>(level, (children) => ({ children }));
    trees.set(id, level[0]);
  }
  return function* search(area: Area, inspect?: (count: number) => void) {
    const root = trees.get(area.sheetId);
    if (!root) return;
    const stack = [root];
    while (stack.length) {
      const node = stack.pop()!;
      inspect?.(1);
      if (!intersects(node.area, area)) continue;
      if (node.items) {
        // A sparse gap can overlap every bounding box with no matches.
        // Charge the candidate group even if nothing is yielded.
        inspect?.(node.items.length);
        for (const item of node.items)
          if (intersects(item.area, area)) yield item;
      } else if (node.children)
        for (let i = node.children.length - 1; i >= 0; i--)
          stack.push(node.children[i]);
    }
  };
}
