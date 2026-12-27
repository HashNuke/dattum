import { copySelection, type CopyView } from "@dattum/core";
/**
 * Bind native copy to the presenter selection. Editors keep text selection
 * and native copy. On failure dispatch a bubbling dattam-copy-error event
 * without cell data. Return cleanup for unmount.
 */
export function bindGridCopy(host: HTMLElement, view: CopyView) {
  return bindCopy(host, () => copySelection(view).text);
}
export function bindCopy(host: HTMLElement, serialize: () => string) {
  function copy(event: ClipboardEvent) {
    const target = event.target as HTMLElement;
    if (event.defaultPrevented || (target !== host && target.tagName !== "TD"))
      return;
    event.preventDefault();
    try {
      if (!event.clipboardData) throw Error("No clipboard");
      event.clipboardData.setData("text/plain", serialize());
    } catch {
      const EventClass = host.ownerDocument.defaultView!.CustomEvent;
      host.dispatchEvent(
        new EventClass("dattam-copy-error", { bubbles: true }),
      );
    }
  }
  host.addEventListener("copy", copy);
  return () => host.removeEventListener("copy", copy);
}
