import type { IconNode } from "lucide";
// Create nodes in the embedding document, including iframe and popup hosts.
const ns = "http://www.w3.org/2000/svg";
function baseIcon(doc: Document) {
  const svg = doc.createElementNS(ns, "svg");
  svg.setAttribute("class", "lucide");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("focusable", "false");
  return svg;
}
// The default ribbon uses only path data, so a plain host can leave out
// the generic Lucide node list renderer and its element traversal.
export function strokeIcon(doc: Document, d: string) {
  const svg = baseIcon(doc);
  const path = doc.createElementNS(ns, "path");
  path.setAttribute("d", d);
  svg.append(path);
  return svg;
}
export function artwork(doc: Document, icon: IconNode) {
  const svg = baseIcon(doc);
  for (const [tag, attributes] of icon) {
    const el = doc.createElementNS(ns, tag);
    for (const [name, value] of Object.entries(attributes))
      el.setAttribute(name, String(value));
    svg.append(el);
  }
  return svg;
}
