import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  createGridPresenter,
  type Editor,
  type GridPresenter,
} from "@dattam/core";
import { mountGrid } from "@dattam/dom";
import { DattamProvider, Grid } from "@dattam/react";

/** Make subscription lifetime explicit even when React replays effects in StrictMode. */
export function Presentation({ editor }: { editor: Editor }) {
  const [presenter, setPresenter] = useState<GridPresenter>();
  useLayoutEffect(() => {
    const next = createGridPresenter(editor);
    setPresenter(next);
    return () => next.dispose();
  }, [editor]);
  return presenter?.editor === editor ? <Demo presenter={presenter} /> : null;
}

function PlainGrid({ editor }: { editor: Editor }) {
  const host = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => mountGrid(host.current!, editor), [editor]);
  return <div ref={host} className="dattam-viewport" />;
}

function Demo({ presenter }: { presenter: GridPresenter }) {
  const [peer, setPeer] = useState(true);
  const [inspect, setInspect] = useState(true);
  const { selectionLabel, draft, actions, focus, display, selection, sort } =
    useSyncExternalStore(presenter.subscribe, presenter.getSnapshot);
  const reorder = () => presenter.send({ type: "sort", field: "item" });
  return (
    <div
      className="presentation"
      onKeyDownCapture={(e) => {
        if (
          e.altKey &&
          e.key.toLowerCase() === "s" &&
          !e.nativeEvent.isComposing
        ) {
          e.preventDefault();
          reorder();
        }
      }}
    >
      <div className="controls">
        <h1>Shared inventory</h1>
        <button onMouseDown={(e) => e.preventDefault()} onClick={reorder}>
          Sort item {sort?.descending === false ? "Z–A" : "A–Z"}
        </button>
        <button onClick={() => setPeer(!peer)}>
          {peer ? "Hide" : "Show"} DOM view
        </button>
        <button onClick={() => setInspect(!inspect)}>
          {inspect ? "Hide" : "Show"} inspector
        </button>
      </div>
      <p>
        Edit a value in React. Use <kbd>Alt + S</kbd> to sort while typing, then
        press Enter to update both views.
      </p>
      <div className="peers">
        <div>
          <h2>React</h2>
          <DattamProvider editor={presenter.editor}>
            <Grid presenter={presenter} />
          </DattamProvider>
        </div>
        {peer && (
          <div>
            <h2>Plain DOM</h2>
            <PlainGrid editor={presenter.editor} />
          </div>
        )}
      </div>
      {inspect && (
        <aside>
          <h2>React presenter</h2>
          <dl>
            {Object.entries({
              Selection: selectionLabel,
              Sort: sort
                ? sort.field + (sort.descending ? " Z–A" : " A–Z")
                : "Unsorted",
              Target: draft?.label ?? selectionLabel,
              Stored: display.read(draft?.position ?? selection),
              Draft: draft?.text ?? "—",
              Actions: actions.join(", "),
              Focus: focus ? focus.kind + " #" + focus.id : "—",
            }).map(([label, value]) => (
              <div key={label}>
                <dt>{label}</dt>
                <dd>{value}</dd>
              </div>
            ))}
          </dl>
          {draft && (
            <div className="controls">
              <button
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => presenter.send({ type: "commit" })}
              >
                Commit
              </button>
              <button
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => presenter.send({ type: "cancel" })}
              >
                Cancel
              </button>
              {draft.error && <span role="alert">{draft.error}</span>}
            </div>
          )}
        </aside>
      )}
    </div>
  );
}
