import { useLayoutEffect, useState, useSyncExternalStore } from "react";
import { transformModel } from "./transform-model";
type Model = ReturnType<typeof transformModel>;
export function TransformPanel() {
  const [model, set] = useState<Model>();
  useLayoutEffect(() => {
    const instance = transformModel();
    set(instance);
    return () => instance.dispose();
  }, []);
  return model ? <Review model={model} /> : null;
}
function Review({ model }: { model: Model }) {
  const s = useSyncExternalStore(model.subscribe, model.getSnapshot);
  return (
    <>
      <h2>Review reference changes</h2>
      <p>
        Preview a change in this sample workbook. Retargeting selects the two
        direct B5 references in Sales!D2. Use Reset formulas for a fresh
        example.
      </p>
      <label>
        <input
          type="checkbox"
          checked={s.locked}
          onChange={(e) => model.protect(e.target.checked)}
        />{" "}
        Protect D2
      </label>
      <div className="agent-actions">
        <button onClick={() => model.preview("row")}>
          Insert before row 5
        </button>
        <button onClick={() => model.preview("column")}>
          Insert before column B
        </button>
        <button onClick={() => model.preview("retarget")}>
          Retarget B5 to C5
        </button>
      </div>
      <div role="status" style={{ overflowWrap: "anywhere" }}>
        {s.message}
      </div>
      {s.pending && (
        <ul>
          {s.lines.map((line) => (
            <li key={line}>{line}</li>
          ))}
        </ul>
      )}
      <div className="agent-actions">
        <button onClick={model.commit} disabled={!s.pending}>
          Commit changes
        </button>
        <button onClick={model.cancel} disabled={!s.pending}>
          Cancel preview
        </button>
        <button onClick={model.compete}>Change A1</button>
        <button onClick={model.undo} disabled={!s.canUndo}>
          Undo changes
        </button>
        <button onClick={model.redo} disabled={!s.canRedo}>
          Redo changes
        </button>
      </div>
      <div style={{ overflow: "auto" }}>
        <table className="dependency-grid">
          <caption>Committed cells · revision {s.revision}</caption>
          <thead>
            <tr>
              <th>Cell</th>
              <th>Formula</th>
              <th>Value</th>
            </tr>
          </thead>
          <tbody>
            {s.rows.map((r) => (
              <tr key={r.address}>
                <td>{r.address}</td>
                <td>{r.formula}</td>
                <td>{r.result}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
}
