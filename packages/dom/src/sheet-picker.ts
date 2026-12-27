import { Check, Search, X } from "lucide";
import { worksheetTabs, type WorkbookPresenter } from "@dattam/core";
import { artwork } from "./artwork.js";

let serial = 0;

/** The native dialog owns keyboard focus. Keep the current sheet selected
 * while the search input points at the highlighted candidate. The owner
 * dismisses this particular instance when its captured view changes. */
export function sheetPicker(
  anchor: HTMLButtonElement,
  snapshot: ReturnType<WorkbookPresenter["getSnapshot"]>,
  finish: (id?: string) => void,
) {
  const doc = anchor.ownerDocument,
    win = doc.defaultView!;
  const dialog = doc.createElement("dialog"),
    head = doc.createElement("div"),
    input = doc.createElement("input"),
    list = doc.createElement("div"),
    empty = doc.createElement("div"),
    close = doc.createElement("button");
  const uid = "dattam-picker-" + ++serial;
  dialog.className = "dattam-picker";
  dialog.setAttribute("aria-label", "All sheets");
  input.type = "search";
  input.autocomplete = "off";
  input.placeholder = "Search sheets";
  input.setAttribute("role", "combobox");
  input.setAttribute("aria-label", input.placeholder);
  input.setAttribute("aria-autocomplete", "list");
  input.setAttribute("aria-expanded", "true");
  input.setAttribute("aria-controls", uid);
  list.id = uid;
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", "Worksheets");
  empty.setAttribute("role", "status");
  close.type = "button";
  close.setAttribute("aria-label", "Close sheet list");
  close.append(artwork(doc, X));
  close.onclick = () => finish();
  head.append(artwork(doc, Search), input, close);
  dialog.append(head, list, empty);

  let matches: ReturnType<typeof worksheetTabs>,
    index = -1;
  function highlight(next: number) {
    const previous = list.children[index];
    previous?.removeAttribute("data-highlighted");
    index = next;
    const row = list.children[index] as HTMLElement | undefined;
    if (!row) {
      input.removeAttribute("aria-activedescendant");
      return;
    }
    input.setAttribute("aria-activedescendant", row.id);
    row.setAttribute("data-highlighted", "");
    const { top, bottom } = row.getBoundingClientRect();
    const bounds = list.getBoundingClientRect();
    if (top < bounds.top) list.scrollTop += top - bounds.top;
    else if (bottom > bounds.bottom) list.scrollTop += bottom - bounds.bottom;
  }
  function filter() {
    matches = worksheetTabs(snapshot, input.value);
    empty.hidden = matches.length !== 0;
    empty.textContent = matches.length ? "" : "No matching sheets";
    list.replaceChildren(
      ...matches.map(({ label, id, selected }, i) => {
        const row = doc.createElement("div");
        row.id = uid + "-" + i;
        row.setAttribute("role", "option");
        row.setAttribute("aria-selected", String(selected));
        row.textContent = label;
        if (selected) row.prepend(artwork(doc, Check));
        row.onmousedown = (e) => e.preventDefault();
        row.onclick = () => {
          if (row.parentNode === list) finish(id);
        };
        return row;
      }),
    );
    const current = matches.findIndex((item) => item.selected);
    highlight(matches.length ? Math.max(0, current) : -1);
  }
  input.oninput = filter;
  input.onkeydown = (e) => {
    if (e.isComposing || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey)
      return;
    const n = matches.length;
    if (e.key === "Enter") {
      e.preventDefault();
      if (index >= 0) finish(matches[index].id);
      return;
    }
    if (!n) return;
    // Leave the native editing keys alone when the user has typed a query.
    if (e.key === "ArrowDown") highlight((index + 1) % n);
    else if (e.key === "ArrowUp") highlight((index + n - 1) % n);
    else if (e.key === "Home" && !input.value) highlight(0);
    else if (e.key === "End" && !input.value) highlight(n - 1);
    else return;
    e.preventDefault();
  };
  dialog.onkeydown = (e) => {
    if (!e.isComposing && e.key === "Escape") {
      e.preventDefault();
      finish();
    }
    e.stopPropagation();
  };
  dialog.oncancel = (e) => {
    e.preventDefault();
    finish();
  };
  dialog.onclose = () => finish();
  dialog.onclick = (e) => {
    if (e.target !== dialog) return;
    const { top, bottom, left, right } = dialog.getBoundingClientRect();
    if (
      e.clientY < top ||
      e.clientY > bottom ||
      e.clientX < left ||
      e.clientX > right
    )
      finish();
  };
  function position() {
    const { left, top } = anchor.getBoundingClientRect();
    const bottom = Math.max(
      8,
      Math.min(win.innerHeight - top + 4, win.innerHeight - 180),
    );
    dialog.style.bottom = bottom + "px";
    dialog.style.maxHeight = Math.max(0, win.innerHeight - bottom - 8) + "px";
    dialog.style.left =
      Math.max(8, Math.min(left - 4, win.innerWidth - dialog.offsetWidth - 8)) +
      "px";
    if (index >= 0) highlight(index);
  }
  return {
    show() {
      dialog.showModal();
      // The initial focus can synchronously tear down the whole view.
      if (!dialog.open) return;
      position();
      filter();
      win.addEventListener("resize", position);
      input.focus({ preventScroll: true });
    },
    dialog,
    dispose() {
      win.removeEventListener("resize", position);
      dialog.onclose = null;
      dialog.close();
      dialog.remove();
    },
  };
}
