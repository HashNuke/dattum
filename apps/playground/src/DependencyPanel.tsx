import { useLayoutEffect, useState, useSyncExternalStore } from "react";
import { dependencyModel } from "./dependency-model";
type Model = ReturnType<typeof dependencyModel>;
export function DependencyPanel() {
  const [model, set] = useState<Model>();
  useLayoutEffect(() => {
    const instance = dependencyModel();
    set(instance);
    return () => instance.dispose();
  }, []);
  return model ? <Explorer model={model} /> : null;
}
function Explorer({ model }: { model: Model }) {
  const s = useSyncExternalStore(model.subscribe, model.getSnapshot);
  const [area, type] = useState(s.area);
  function inspect(text: string) {
    type(text);
    model.query(text, s.downstream);
  }
  return (
    <div>
      <h2>Trace references</h2>
      <p>
        This separate worksheet has two references to B5 in D2. A2 reads the
        address stored in A1. Choose a cell or column to see which formulas use
        it.
      </p>
      <form
        className="agent-actions"
        onSubmit={(e) => {
          e.preventDefault();
          inspect(area);
        }}
      >
        <label>
          Target area{" "}
          <input value={area} onChange={(e) => type(e.target.value)} />
        </label>
        <button>Find dependents</button>
        <button type="button" onClick={() => inspect("B2:B10")}>
          B2:B10
        </button>
        <label>
          <input
            type="checkbox"
            checked={s.downstream}
            onChange={(e) => model.query(area, e.target.checked)}
          />{" "}
          Include downstream
        </label>
      </form>
      <div style={{ overflow: "auto" }}>
        <table className="dependency-grid">
          <thead>
            <tr>
              <th></th>
              {s.headers.map((h) => (
                <th key={h}>
                  <button
                    aria-label={"Column " + h}
                    onClick={() => inspect(h + ":" + h)}
                  >
                    {h}
                  </button>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {s.rows.map((row, i) => (
              <tr key={i}>
                <th>{i + 1}</th>
                {row.map((c) => (
                  <td key={c.label} data-owner={c.highlight || undefined}>
                    <button
                      onClick={() => inspect(c.label)}
                      aria-label={c.label}
                    >
                      {c.text || "·"}
                      {c.source && <small>{c.source}</small>}
                    </button>
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="agent-actions">
        <button onClick={() => model.target("B5")}>Observe B5</button>
        <button onClick={() => model.target("C5")}>Observe C5</button>
        <button onClick={() => model.target("missing")}>
          Unresolved target
        </button>
      </div>
      {s.error ? (
        <p role="alert">{s.error}</p>
      ) : (
        <div role="status" style={{ overflowWrap: "anywhere" }}>
          <strong>
            {s.lines.length} occurrences · {s.owners.length} owners
          </strong>{" "}
          · {s.area} · revision {s.revision}
          {s.incomplete && <p>Incomplete coverage</p>}
          {s.cycle && <p>Cycle detected</p>}
          {s.truncated && <p>First 100 shown</p>}
          <ul>
            {s.lines.map((line, i) => (
              <li key={i}>{line}</li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
}
