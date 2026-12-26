/** Keep sort actions separate from the sibling resize separator. */
export function sortHeader(
  th: HTMLTableCellElement,
  title: string,
  field: string,
  order?: Readonly<{ field: string; descending: boolean }>,
) {
  let button = th.querySelector("button");
  if (!button) {
    button = th.ownerDocument.createElement("button");
    button.type = "button";
    button.className = "dattam-sort";
    button.dataset.sort = field;
    th.prepend(button);
  }
  const active = order?.field === field;
  if (active)
    th.setAttribute("aria-sort", order.descending ? "descending" : "ascending");
  else th.removeAttribute("aria-sort");
  button.textContent = title;
  button.title = !active
    ? "Sort ascending"
    : order.descending
      ? "Restore source order"
      : "Sort descending";
  button.setAttribute("aria-label", title + " · " + button.title);
  return button;
}
