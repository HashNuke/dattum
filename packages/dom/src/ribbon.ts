import { actionButton } from "./button.js";
import { arrowDelta, actionTarget } from "./keys.js";
import { artwork } from "./artwork.js";
import type { createWorksheetMenus } from "@dattum/core";
import type { IconNode } from "lucide";
// Home artwork adapted from Lucide 1.96 (ISC and MIT, see
// THIRD_PARTY_NOTICES). Join strokes into one path per icon, share the
// rounded box and round small details to the toolbar grid.
// The packaged browser test compares these strokes to the original icons.
const path = (d: string): IconNode => [["path", { d }]];
const box = (
  x: string,
  y: string,
  width: string,
  height = width,
  rx = "2",
): IconNode[number] => ["rect", { x, y, width, height, rx }];
const square = box("3", "3", "18");
const icons: Record<string, IconNode> = {
  autoSum: path("M18 7V5q0-1-1-1H6l5 8-5 8h11q1 0 1-1v-2"),
  showFormulas: [square, ...path("M9 17c2 0 3-1 3-3v-4q0-3 3-3M9 11h6")],
  paste: [
    box("8", "2", "8", "4", "1"),
    ...path("M8 4H6q-2 0-2 2v14q0 2 2 2h12q2 0 2-2V6q0-2-2-2h-2"),
  ],
  copy: [box("8", "8", "14"), ...path("M4 16q-2 0-2-2V4q0-2 2-2h10q2 0 2 2")],
  copyCsv: [square, ...path("M3 9h18M9 3v18")],
  bold: path(
    "M6 12h9a4 4 0 0 1 0 8H7a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h7a4 4 0 0 1 0 8",
  ),
  italic: path("M19 4h-9M14 20H5M15 4 9 20"),
  underline: path("M6 4v6a6 6 0 0 0 12 0V4M4 20h16"),
  border: [square, ...path("M3 12h18M12 3v18")],
  fill: path(
    "M11 7 6 2M19 12H2M20 17Q16 22 20 22Q24 22 20 17M8.5 4.5 11 2h1l8 8v1l-8 8q-2.5 2.5-5 0l-4-4q-2.5-2.5 0-5l3-3",
  ),
  fontColor: path("M4 20h16M6 16l6-12 6 12M8 12h8"),
  left: path("M21 5H3M15 12H3M17 19H3"),
  center: path("M21 5H3M17 12H7M19 19H5"),
  right: path("M21 5H3M21 12H9M21 19H7"),
  wrap: path("M16 16l-3 3 3 3M3 12h14.5a1 1 0 0 1 0 7H13M3 19h6M3 5h18"),
  undo: path("M3 7v6h6M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"),
  redo: path("M21 7v6h-6M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7"),
  clearStyle: path("M4 7V4h16v3M5 20h6M13 4 8 20M15 15l5 5M20 15l-5 5"),
};
export function mountRibbon(
  host: HTMLElement,
  grid: HTMLTableElement,
  model: ReturnType<typeof createWorksheetMenus>,
  status: HTMLElement,
  signal: AbortSignal,
  focus: () => void,
  run: (id: string) => void,
  choose: (index: number, trigger: HTMLButtonElement, last: boolean) => void,
) {
  const doc = host.ownerDocument,
    root = doc.createElement("div");
  root.className = "dattam-ribbon";
  root.role = "toolbar";
  root.ariaLabel = "Home";
  if (!model.ribbon.length) return;
  let cursor = 0;
  const buttons: HTMLButtonElement[] = [];
  const groups = model.ribbon.map((group, i) => {
    const el = doc.createElement("div");
    el.className = "dattam-tools";
    el.role = "group";
    el.ariaLabel = group.label;
    const row = doc.createElement("div"),
      title = doc.createElement("span");
    title.textContent = group.label;
    el.append(row, title);
    root.append(el);
    return model.items("ribbon", i).map(({ id, label, choices }) => {
      if (id === null) {
        row.append(doc.createElement("hr"));
        return;
      }
      const b = actionButton(doc);
      const index = buttons.push(b) - 1;
      b.dataset.command = id;
      b.title = label;
      b.ariaLabel = label;
      b.tabIndex = index === 0 ? 0 : -1;
      if (choices) {
        b.ariaHasPopup = "menu";
        b.ariaExpanded = "false";
        b.onkeydown = (e) => {
          const dy = arrowDelta(e.key)?.[0];
          if (!dy) return;
          e.preventDefault();
          if (!signal.aborted) choose(i, b, dy < 0);
        };
      } else if (Object.hasOwn(icons, id)) {
        b.append(artwork(doc, icons[id]));
        if (
          [
            "autoSum",
            "showFormulas",
            "paste",
            "copy",
            "copyCsv",
            "wrap",
            "clearStyle",
          ].includes(id)
        )
          b.append(label);
      } else b.textContent = label;
      b.onmousedown = (e) => e.preventDefault();
      b.onclick = () => {
        if (signal.aborted) return;
        if (choices) choose(i, b, false);
        else invoke(b);
      };
      b.onfocus = () => {
        buttons[cursor].tabIndex = -1;
        cursor = index;
        b.tabIndex = 0;
      };
      row.append(b);
      return b;
    });
  });
  function update() {
    if (signal.aborted) return;
    groups.forEach((list, i) =>
      model.items("ribbon", i).forEach((item, j) => {
        const b = list[j];
        if (!b) return;
        b.ariaDisabled = String(item.disabled);
        if (item.choices) {
          b.dataset.current = item.current ?? "";
          const selected = item.choices.find((c) => c.key === item.current);
          const value =
            item.current === "mixed"
              ? "Mixed"
              : item.current === "custom"
                ? "Custom"
                : selected?.label;
          b.textContent = value ?? item.label;
          b.title = value ? item.label + " · " + value : item.label;
          b.ariaDescription = value ?? "Default";
          if (selected?.swatch)
            b.style.setProperty("--swatch", selected.swatch);
          else b.style.removeProperty("--swatch");
        }
        if (item.pressed !== undefined) b.ariaPressed = String(item.pressed);
        else b.removeAttribute("aria-pressed");
      }),
    );
  }
  function invoke(button: HTMLButtonElement) {
    if (button.ariaDisabled === "true" || signal.aborted) return;
    run(button.dataset.command!);
  }
  root.onkeydown = (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      focus();
      return;
    }
    const dx = arrowDelta(e.key)?.[1];
    // onfocus updates the single tab stop for keyboard and pointer alike.
    const next = actionTarget(buttons, cursor, e.key, dx);
    if (!next) return;
    e.preventDefault();
    next.focus();
    // Browsers can count a clipped sliver of the command as visible.
    // Reveal the whole button while keeping the nearby sheet in place.
    next.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  };
  grid.addEventListener(
    "keydown",
    (e) => {
      if (
        !(e.target as Element).matches("td") ||
        e.isComposing ||
        e.altKey ||
        e.shiftKey ||
        !(e.ctrlKey || e.metaKey)
      )
        return;
      const id = (
        { b: "bold", i: "italic", u: "underline" } as Record<string, string>
      )[e.key.toLowerCase()];
      const b = buttons.find((b) => b.dataset.command === id);
      if (b) {
        e.preventDefault();
        invoke(b);
      }
    },
    { signal },
  );
  host.insertBefore(root, status);
  update();
  return { update, root };
}
