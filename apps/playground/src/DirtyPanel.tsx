import {
  useLayoutEffect,
  useState,
  useSyncExternalStore,
  type RefObject,
} from "react";
import {
  address,
  createDirtyTracker,
  type DirtyTracker,
  type ChangeSource,
  type SaveCheckpoint,
} from "@dattum/core";
import { bindDirtyMarkers } from "./markers";

type Host = RefObject<HTMLElement | null>;
export function DirtyPanel({
  editor,
  host,
}: {
  editor: ChangeSource;
  host: Host;
}) {
  const [active, set] = useState<{
    editor: ChangeSource;
    tracker: DirtyTracker;
  }>();
  useLayoutEffect(() => {
    const tracker = createDirtyTracker(editor);
    set({ editor, tracker });
    return () => tracker.dispose();
  }, [editor]);
  return active?.editor === editor ? (
    <Controls tracker={active.tracker} host={host} />
  ) : null;
}
function Controls({ tracker, host }: { tracker: DirtyTracker; host: Host }) {
  const state = useSyncExternalStore(tracker.subscribe, tracker.getSnapshot);
  const [enabled, enable] = useState(true);
  const [token, save] = useState<SaveCheckpoint>();
  const [message, report] = useState("");
  useLayoutEffect(() => {
    if (enabled && host.current) return bindDirtyMarkers(host.current, tracker);
  }, [enabled, host, tracker]);
  function finish(success: boolean) {
    if (!token) return;
    if (success) tracker.acknowledge(token);
    else tracker.fail(token);
    report(
      success
        ? "Saved revision " + token.revision
        : "Save failed. Changes retained.",
    );
    save(undefined);
  }
  return (
    <div data-testid="dirty-tracker" className="dirty-panel">
      <div>
        <strong>{state.dirty ? "Unsaved" : "Clean"}</strong> · {state.count}{" "}
        changed cells {state.schema && "· Schema changed"}
        <label>
          <input
            type="checkbox"
            checked={enabled}
            onChange={(e) => enable(e.target.checked)}
          />
          Show dirty markers
        </label>
      </div>
      {state.count > 0 && (
        <p>
          {tracker
            .list(8)
            .map((t) => ("id" in t ? t.id + "." + t.field : address(t)))
            .join(", ")}
          {state.count > 8 ? " …" : ""}
        </p>
      )}
      <div>
        <span>Simulated save</span>
        {token ? (
          <>
            <span>Saving revision {token.revision}</span>
            <button onClick={() => finish(true)}>Finish save</button>
            <button onClick={() => finish(false)}>Fail save</button>
          </>
        ) : (
          <button
            disabled={!state.dirty}
            onClick={() => {
              report("");
              save(tracker.checkpoint());
            }}
          >
            Start save
          </button>
        )}
        <span>{message}</span>
      </div>
    </div>
  );
}
