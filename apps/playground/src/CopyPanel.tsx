import { useSyncExternalStore, useLayoutEffect, useRef, useState } from "react";
import {
  columnName,
  copySelection,
  type CopyOptions,
  type CopyView,
} from "@dattam/core";

// The browser cannot cancel a submitted write. Serialize submissions even
// when the originating panel is closed or replaced during a permission prompt.
let writing = false;
const listeners = new Set<() => void>();
function watch(listener: () => void) {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}
function busy(value: boolean) {
  writing = value;
  for (const listener of listeners) listener();
}
type Output = ReturnType<typeof copySelection>;
export function CopyPanel({
  view,
  source = false,
}: {
  view: CopyView;
  source?: boolean;
}) {
  const [format, choose] = useState<Output["format"]>("tsv");
  const [raw, setRaw] = useState(false);
  const [headers, setHeaders] = useState(false);
  const [formulas, setFormulas] = useState(false);
  const [safe, setSafe] = useState(true);
  const [preview, setPreview] = useState<Output>();
  const [message, setMessage] = useState("");
  const [sample, read] = useState<string[][]>();
  const pending = useSyncExternalStore(watch, () => writing);
  const task = useRef(0);
  function fields() {
    const snapshot = view.getSnapshot();
    const { anchor, extent } = snapshot.band;
    const columns =
      "state" in snapshot
        ? snapshot.state.columns
        : "data" in snapshot && snapshot.data.kind === "table"
          ? snapshot.data.columns
          : undefined;
    const count = Math.abs(anchor.column - extent.column) + 1;
    const names = Array.from({ length: Math.min(count, 6) }, (_, i) => {
      const index = Math.min(anchor.column, extent.column) + i;
      return columns?.[index].title ?? columnName(index);
    });
    return names.join(", ") + (count > 6 ? " …" : "");
  }
  const box = useRef<HTMLTextAreaElement>(null);
  function clear() {
    task.current++;
    setPreview(undefined);
    setMessage("");
    read(undefined);
  }
  useLayoutEffect(() => {
    clear();
    const stop = view.subscribe(clear);
    return () => {
      task.current++;
      stop();
    };
  }, [view]);
  async function run(write: boolean) {
    clear();
    const id = task.current;
    const options: CopyOptions = {
      format,
      representation: raw ? "raw" : "display",
      headers,
      formulas: source && formulas,
      safe,
    };
    let output: Output;
    try {
      output = copySelection(view, options);
      setPreview(output);
    } catch (e) {
      setMessage(e instanceof Error ? e.message : "Copy unavailable");
      return;
    }
    if (!write || writing) return;
    busy(true);
    try {
      if (format === "html") {
        const html = new Blob([output.text], { type: "text/html" });
        await navigator.clipboard.write([
          new ClipboardItem({ "text/html": html }),
        ]);
      } else await navigator.clipboard.writeText(output.text);
      if (id === task.current)
        setMessage("Copied " + format.toUpperCase() + " to the clipboard.");
    } catch {
      if (id !== task.current) return;
      setMessage("Clipboard unavailable. Select the preview for manual copy.");
      requestAnimationFrame(() => {
        if (task.current === id) box.current?.select();
      });
    } finally {
      busy(false);
    }
  }
  function inspect() {
    if (!preview || preview.format !== "json") return;
    const { rows } = JSON.parse(preview.text) as { rows: unknown[][] };
    read(
      rows.slice(0, 5).map((r) => r.slice(0, 6).map((v) => JSON.stringify(v))),
    );
    setMessage(
      rows.length + " rows read · showing up to five rows and six columns",
    );
  }
  return (
    <details
      className="copy-options dattam-controls"
      onToggle={(e) => {
        if (!e.currentTarget.open) clear();
      }}
    >
      <summary>Copy options</summary>
      <div onChange={clear}>
        <label>
          Copy format{" "}
          <select
            value={format}
            onChange={(e) => choose(e.target.value as Output["format"])}
          >
            {(["tsv", "csv", "html", "json"] as const).map((f) => (
              <option key={f} value={f}>
                {f.toUpperCase()}
              </option>
            ))}
          </select>
        </label>
        <label>
          Copy values{" "}
          <select
            value={raw ? "raw" : "display"}
            onChange={(e) => setRaw(e.target.value === "raw")}
          >
            <option value="display">Displayed text</option>
            <option value="raw">Raw values</option>
          </select>
        </label>
        <label>
          <input
            type="checkbox"
            checked={headers}
            onChange={(e) => setHeaders(e.target.checked)}
          />
          Include headers
        </label>
        {source && (
          <label>
            <input
              type="checkbox"
              checked={formulas}
              onChange={(e) => setFormulas(e.target.checked)}
            />
            Include formula source
          </label>
        )}
        {format !== "json" && (
          <label>
            <input
              type="checkbox"
              checked={safe}
              onChange={(e) => setSafe(e.target.checked)}
            />
            Prefix formula-like text
          </label>
        )}
      </div>
      <div>
        <button onClick={() => run(false)}>Preview copy</button>
        <button disabled={pending} onClick={() => run(true)}>
          Copy selection
        </button>
        {preview && <button onClick={clear}>Clear preview</button>}
      </div>
      <p>
        Raw JSON retains types. Cached formula results are unverified. Quoted
        multiline fields need a compatible reader.
      </p>
      {preview && (
        <>
          <p>
            {preview.rows} rows × {preview.columns} columns ·{" "}
            {raw ? "Raw" : "Displayed"} {format.toUpperCase()} · {fields()}
          </p>
          <textarea
            rows={4}
            ref={box}
            aria-label="Copy preview"
            readOnly
            value={preview.text}
            onFocus={(e) => e.currentTarget.select()}
          />
          {format === "json" && <button onClick={inspect}>Read preview</button>}
        </>
      )}
      {pending && <p role="status">Waiting for the clipboard…</p>}
      {message && <p role="status">{message}</p>}
      {sample && (
        <div className="typed-records">
          <table aria-label="Parsed JSON">
            <tbody>
              {sample.map((row, i) => (
                <tr key={i}>
                  {row.map((v, j) => (
                    <td key={j}>{v}</td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </details>
  );
}
