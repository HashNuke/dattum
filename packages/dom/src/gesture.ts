/** Bind one pointer to one grid. The committed resize has its own pointerup
 * action. Every other exit must discard pending work, including a sheet switch
 * or capture loss after the grid leaves its document. */
export function gridGesture<T extends { id: number }>(
  grid: HTMLTableElement,
  current: () => T | undefined,
  stop: () => void,
  move: (event: PointerEvent, active: T) => void,
  commit?: (event: PointerEvent, active: T) => void,
) {
  const doc = grid.ownerDocument,
    win = doc.defaultView!;
  const events = new win.AbortController();
  const { signal } = events;
  // A queued frame can run before the browser delivers capture loss.
  function attached() {
    if (grid.isConnected && grid.ownerDocument === doc) return true;
    stop();
    return false;
  }
  function observe(event: PointerEvent) {
    const active = current();
    if (active?.id !== event.pointerId || !attached()) return;
    switch (event.type) {
      case "pointermove":
        return move(event, active);
      case "pointerup":
        return (commit ?? stop)(event, active);
      case "lostpointercapture":
        if (event.target !== grid && event.target !== doc) return;
    }
    stop();
  }
  // A detached capture target redirects loss to its document. A shadow
  // host retargets it, so also listen directly on the capturing table.
  for (const name of [
    "pointermove",
    "pointerup",
    "pointercancel",
    "lostpointercapture",
  ] as const)
    doc.addEventListener(name, observe, { signal });
  grid.addEventListener("lostpointercapture", observe, { signal });
  grid.addEventListener("dattumview", stop, { signal });
  win.addEventListener("blur", stop, { signal });
  doc.addEventListener(
    "keydown",
    (event) => {
      if (event.key !== "Escape" || !current()) return;
      if (commit) {
        event.preventDefault();
        event.stopPropagation();
      }
      stop();
    },
    { signal, capture: !!commit },
  );
  return {
    doc,
    win,
    signal,
    attached,
    dispose() {
      stop();
      events.abort();
    },
  };
}
