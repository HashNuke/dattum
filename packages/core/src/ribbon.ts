import { appearanceAt, type CellAppearance } from "./appearance.js";
import type { MenuContext, MenuCommand, MenuGroup } from "./menus.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";
import { intersects, mergeAt } from "./layout.js";
type Snapshot = MenuContext["snapshot"];
const group = (label: string, ...items: string[]) =>
  Object.freeze({ label, items: Object.freeze(items) });
/** Built-in Home groups. Choose a subset or compose custom groups with registered command IDs. */
export const homeRibbon: readonly MenuGroup[] = Object.freeze([
  group("Clipboard", "paste", "copy", "copyCsv"),
  group("Font", "bold", "italic", "underline", "border", "fill", "fontColor"),
  group("Alignment", "left", "center", "right", "wrap"),
  group("Editing", "undo", "redo", "clearStyle"),
]);
// Partition at existing style boundaries, independent of the number of selected cells.
// A partial overlap must not overwrite colors or other attributes outside the patch.
export function styleBlocks<T>(
  { book, sheetId, formatRange: r }: Snapshot,
  layer: "appearance" | "code",
  read: (...args: Parameters<typeof appearanceAt>) => T,
) {
  const end = r.row + r.rows,
    right = r.column + r.columns;
  const ys = new Set([r.row, end]),
    xs = new Set([r.column, right]);
  for (const s of book.formats ?? []) {
    if (s.sheetId !== sheetId || s[layer] === undefined || !intersects(r, s))
      continue;
    ys.add(Math.max(s.row, r.row));
    ys.add(Math.min(s.row + s.rows, end));
    xs.add(Math.max(s.column, r.column));
    xs.add(Math.min(s.column + s.columns, right));
    if ((ys.size - 1) * (xs.size - 1) > 1024) return;
  }
  for (const merge of book.layout ?? []) {
    if (
      merge.kind !== "merge" ||
      merge.sheetId !== sheetId ||
      !intersects(r, merge)
    )
      continue;
    ys.add(merge.row);
    ys.add(merge.row + merge.rows);
    xs.add(merge.column);
    xs.add(merge.column + merge.columns);
    if ((ys.size - 1) * (xs.size - 1) > 1024) return;
  }
  const y = [...ys].sort((a, b) => a - b),
    x = [...xs].sort((a, b) => a - b);
  let hiddenStyles = false;
  const result = y.slice(0, -1).flatMap((row, i) =>
    x.slice(0, -1).flatMap((column, j) => {
      const merge = mergeAt(book, { sheetId, row, column });
      if (merge && (merge.row !== row || merge.column !== column)) {
        // A whole-merge write would destroy hidden formatting on unmerge.
        if (read(book, { sheetId, row, column }) !== read(book, merge))
          hiddenStyles = true;
        return [];
      }
      return [
        {
          sheetId,
          row,
          column,
          rows: merge?.rows ?? y[i + 1] - row,
          columns: merge?.columns ?? x[j + 1] - column,
          value: read(book, { sheetId, row, column }),
        },
      ];
    }),
  );
  return hiddenStyles ? undefined : result;
}
const cache = new WeakMap<
  Snapshot,
  ReturnType<typeof styleBlocks<CellAppearance | undefined>>
>();
export function areas(s: Snapshot) {
  if (!cache.has(s)) {
    const blocks = styleBlocks(s, "appearance", appearanceAt);
    // Avoid turning an axis default into a large finite rectangle at export.
    cache.set(
      s,
      blocks?.some(
        (b) =>
          (s.wholeColumns && b.rows !== s.range.rows) ||
          (s.wholeRows && b.columns !== s.range.columns),
      )
        ? undefined
        : blocks,
    );
  }
  return cache.get(s);
}
/** Apply a single attribute to each homogeneous block as one history entry. */
export function applyAttribute<K extends keyof CellAppearance>(
  p: WorkbookPresenter,
  snapshot: Snapshot,
  key: K,
  value: CellAppearance[K],
) {
  const parts = areas(snapshot);
  if (!parts)
    throw Error("Selection contains protected styles or too many regions");
  const patches = parts.map(({ value: appearance, ...at }) => {
    const next = { ...appearance };
    if (value === undefined) delete next[key];
    else next[key] = value;
    return { ...at, appearance: Object.keys(next).length ? next : null };
  });
  p.formatSelection(snapshot, patches);
}
export function ribbonActions(p: WorkbookPresenter) {
  const actions: MenuCommand[] = [];
  function toggle<K extends keyof CellAppearance>(
    id: string,
    label: string,
    key: K,
    value: CellAppearance[K],
  ) {
    function pressed({ snapshot }: MenuContext) {
      const parts = areas(snapshot);
      if (!parts) return false;
      const matches = parts.filter((b) => {
        const actual = b.value?.[key];
        return typeof actual === "string" && actual.startsWith("#")
          ? actual.toUpperCase() === value
          : actual === value;
      }).length;
      return matches === parts.length
        ? true
        : matches
          ? ("mixed" as const)
          : false;
    }
    actions.push({
      id,
      label,
      pressed,
      enabled: (ctx) => !!areas(ctx.snapshot),
      run(ctx) {
        applyAttribute(
          p,
          ctx.snapshot,
          key,
          pressed(ctx) === true ? undefined : value,
        );
      },
    });
  }
  toggle("bold", "Bold", "bold", true);
  toggle("italic", "Italic", "italic", true);
  toggle("underline", "Underline", "underline", true);
  toggle("border", "All borders", "border", "#536173");
  toggle("fill", "Yellow fill", "fill", "#FFF2A8");
  toggle("fontColor", "Red text", "color", "#BB2633");
  toggle("left", "Align left", "align", "left");
  toggle("center", "Center", "align", "center");
  toggle("right", "Align right", "align", "right");
  toggle("wrap", "Wrap text", "wrap", true);
  actions.push({
    id: "clearStyle",
    label: "Clear styles",
    run({ snapshot }) {
      p.formatSelection(snapshot, [
        {
          sheetId: snapshot.sheetId,
          ...snapshot.formatRange,
          appearance: null,
        },
      ]);
    },
  });
  return actions;
}
