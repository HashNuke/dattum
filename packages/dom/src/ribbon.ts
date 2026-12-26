import type { createWorksheetMenus } from "@dattam/core";
// Compact stroke icons inherit the active theme and keep host labels as text.
const paths: Record<string, string> = {
  paste: "M9 5H5v16h14V5h-4 M9 3h6v4H9z M8 12h8 M8 16h6",
  copy: "M8 8h12v13H8z M15 5V3H4v13h1",
  copyCsv: "M3 5h18v14H3z M3 10h18 M3 14h18 M9 5v14 M15 5v14",
  bold: "M7 4h6a4 4 0 0 1 0 8H7zm0 8h7a4 4 0 0 1 0 8H7z",
  italic: "M11 4h8M5 20h8M15 4 9 20",
  underline: "M6 3v8a6 6 0 0 0 12 0V3 M5 21h14",
  border: "M3 3h18v18H3z M3 12h18 M12 3v18",
  fill: "M4 3l8 8 M10 4l9 9-9 8-8-8z M3 13h15 M20 16q-4 5 0 5t0-5",
  fontColor: "M6 17 12 3l6 14 M8 13h8 M3 21h18",
  left: "M3 5h18 M3 10h12 M3 15h18 M3 20h9",
  center: "M3 5h18 M6 10h12 M3 15h18 M8 20h8",
  right: "M3 5h18 M9 10h12 M3 15h18 M12 20h9",
  wrap: "M3 5h18 M3 11h14a4 4 0 0 1 0 8h-4m3-3-3 3 3 3 M3 19h6",
  undo: "M4 11h10a6 6 0 0 1 6 6v2 M10 5l-6 6 6 6",
  redo: "M20 11H10a6 6 0 0 0-6 6v2 M14 5l6 6-6 6",
  clearStyle: "M3 14 14 3l7 7-11 11H9z M7 10l7 7 M10 21h11",
};
const captions: Record<string, string> = {
  currency: "$",
  percent: "%",
  groupDigits: ",",
  paste: "Paste",
  copy: "Copy",
  copyCsv: "Copy as CSV",
  wrap: "Wrap text",
  clearStyle: "Clear styles",
};
export function mountRibbon(
  host: HTMLElement,
  grid: HTMLTableElement,
  model: ReturnType<typeof createWorksheetMenus>,
  status: HTMLElement,
  signal: AbortSignal,
  choose: (index: number, trigger: HTMLButtonElement, last: boolean) => void,
) {
  const doc = host.ownerDocument,
    root = doc.createElement("div");
  root.className = "dattam-ribbon";
  root.setAttribute("role", "toolbar");
  root.setAttribute("aria-label", "Home");
  if (!model.ribbon.length) return;
  let cursor = 0;
  const buttons: HTMLButtonElement[] = [];
  const groups = model.ribbon.map((group, i) => {
    const el = doc.createElement("div");
    el.className = "dattam-tools";
    el.setAttribute("role", "group");
    el.setAttribute("aria-label", group.label);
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
      const b = doc.createElement("button");
      buttons.push(b);
      b.type = "button";
      b.dataset.command = id;
      b.title = label;
      b.setAttribute("aria-label", label);
      b.tabIndex = buttons.length === 1 ? 0 : -1;
      if (choices) {
        b.setAttribute("aria-haspopup", "menu");
        b.setAttribute("aria-expanded", "false");
        b.onkeydown = (e) => {
          if (e.key !== "ArrowUp" && e.key !== "ArrowDown") return;
          e.preventDefault();
          if (!signal.aborted) choose(i, b, e.key === "ArrowUp");
        };
      } else if (Object.hasOwn(paths, id)) {
        const ns = "http://www.w3.org/2000/svg",
          svg = doc.createElementNS(ns, "svg"),
          path = doc.createElementNS(ns, "path");
        svg.setAttribute("viewBox", "0 0 24 24");
        svg.setAttribute("aria-hidden", "true");
        path.setAttribute("d", paths[id]);
        svg.append(path);
        b.append(svg);
        if (Object.hasOwn(captions, id)) b.append(captions[id]);
      } else b.textContent = Object.hasOwn(captions, id) ? captions[id] : label;
      b.onmousedown = (e) => e.preventDefault();
      b.onclick = () => {
        if (signal.aborted) return;
        if (choices) choose(i, b, false);
        else invoke(b);
      };
      b.onfocus = () => {
        buttons[cursor].tabIndex = -1;
        cursor = buttons.indexOf(b);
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
        b.setAttribute("aria-disabled", String(item.disabled));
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
          b.setAttribute("aria-description", value ?? "Default");
          if (selected?.swatch)
            b.style.setProperty("--swatch", selected.swatch);
          else b.style.removeProperty("--swatch");
        }
        if (item.pressed !== undefined)
          b.setAttribute("aria-pressed", String(item.pressed));
        else b.removeAttribute("aria-pressed");
      }),
    );
  }
  const focus = () =>
    grid.querySelector<HTMLElement>('td[tabindex="0"]')?.focus();
  function invoke(button: HTMLButtonElement) {
    if (button.getAttribute("aria-disabled") === "true" || signal.aborted)
      return;
    status.textContent = "";
    focus();
    const previous = doc.activeElement;
    void model
      .run(button.dataset.command!, "ribbon")
      .catch((error) => {
        if (!signal.aborted)
          status.textContent =
            error instanceof Error ? error.message : "Command failed";
      })
      .finally(() => {
        update();
        if (
          !signal.aborted &&
          previous &&
          grid.contains(previous) &&
          doc.activeElement === previous
        )
          focus();
      });
  }
  root.onkeydown = (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      focus();
      return;
    }
    if (e.key === "Home") cursor = 0;
    else if (e.key === "End") cursor = buttons.length - 1;
    else if (e.key === "ArrowLeft" || e.key === "ArrowRight")
      cursor =
        (cursor + (e.key === "ArrowLeft" ? -1 : 1) + buttons.length) %
        buttons.length;
    else return;
    e.preventDefault();
    buttons.forEach((b, j) => (b.tabIndex = j === cursor ? 0 : -1));
    buttons[cursor].focus();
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
