import { X } from "lucide-react";
import { useLayoutEffect, useRef, type ReactNode } from "react";
import "./worksheet-pane.css";

/** One keyboard-accessible tool beside the live grid, below it on narrow displays. */
export function WorksheetPane({
  title,
  close,
  children,
  focusControl,
}: {
  title: string;
  close: () => void;
  children: ReactNode;
  focusControl?: boolean;
}) {
  const pane = useRef<HTMLElement>(null);
  useLayoutEffect(() => {
    const first = focusControl
      ? pane.current?.querySelector<HTMLElement>(".pane-content select")
      : undefined;
    const target = first ?? pane.current;
    target?.focus({ preventScroll: true });
    // On a short landscape viewport the sheet and pane share the page's
    // scroll area. Avoid leaving the initial keyboard target below the fold.
    if (target) {
      const area = target.getBoundingClientRect();
      if (area.top < 0 || area.bottom > window.innerHeight) {
        pane.current?.scrollIntoView({ block: "end" });
        // Extra status lines can also require the pane itself to scroll.
        first?.scrollIntoView({ block: "center" });
      }
    }
  }, [title, focusControl]);
  return (
    <aside
      ref={pane}
      className="worksheet-pane"
      aria-label={title}
      tabIndex={-1}
      onKeyDown={(event) => {
        if (
          event.key === "Escape" &&
          !event.nativeEvent.isComposing &&
          !event.defaultPrevented
        ) {
          event.preventDefault();
          close();
        }
      }}
    >
      <h2>
        {title}
        <button
          type="button"
          aria-label={"Close " + title.toLowerCase()}
          onClick={close}
        >
          <X size={18} aria-hidden="true" />
        </button>
      </h2>
      <div className="pane-content">{children}</div>
    </aside>
  );
}
