import { clipboardJob } from "./clipboard-job";
import { useSyncExternalStore, useLayoutEffect, useRef, useState } from "react";
import {
  columnName,
  copySelection,
  type CopyOptions,
  type CopyView,
} from "@dattum/core";

type Output = ReturnType<typeof copySelection>;
type Delivery = { current: ((copied: boolean) => void) | null };

// Permission prompts can outlive a closed workbook. The browser's pending
// promise must retain neither the render scope nor the submitted snapshot.
function settle(
  write: Promise<void>,
  finish: (copied: boolean) => void,
  result: Delivery,
) {
  function complete(copied: boolean) {
    const deliver = result.current;
    result.current = null;
    finish(copied);
    deliver?.(copied);
  }
  void write.then(
    () => complete(true),
    () => complete(false),
  );
}

export function CopyPanel({
  view,
  source = false,
  docked,
}: {
  view: CopyView;
  source?: boolean;
  docked?: { label: string; disabled: boolean };
}) {
  const [format, choose] = useState<Output["format"]>("tsv");
  const [raw, setRaw] = useState(false);
  const [headers, setHeaders] = useState(false);
  const [formulas, setFormulas] = useState(false);
  const [safe, setSafe] = useState(true);
  const [preview, setPreview] = useState<Output>();
  const [message, setMessage] = useState("");
  const [sample, read] = useState<string[][]>();
  const pending =
    useSyncExternalStore(clipboardJob.watch, clipboardJob.read)?.status ===
    "pending";
  const disabled = docked?.disabled ?? false;
  const task = useRef(0);
  const delivery = useRef<Delivery["current"]>(null);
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
    delivery.current = null;
    setPreview(undefined);
    setMessage("");
    read(undefined);
  }
  useLayoutEffect(() => {
    clear();
    const stop = view.subscribe(clear);
    return () => {
      task.current++;
      delivery.current = null;
      stop();
    };
  }, [view]);
  const expanded = !!docked;
  useLayoutEffect(() => {
    // Keep the result beside the buttons on a short bottom pane.
    if (expanded && preview) box.current?.scrollIntoView({ block: "nearest" });
  }, [expanded, preview]);
  function run(write: boolean) {
    if (disabled) return;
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
    if (
      !write ||
      clipboardJob.read()?.status === "pending" ||
      task.current !== id
    )
      return;
    let plain: string | undefined;
    if (format === "html") {
      // A separate authorization pass protects the text representation.
      try {
        plain = copySelection(view, { ...options, format: "tsv" }).text;
      } catch (error) {
        setMessage(error instanceof Error ? error.message : "Copy unavailable");
        return;
      }
      if (task.current !== id) return;
    }
    const finish = clipboardJob.begin(docked?.label);
    if (task.current !== id) {
      finish(false);
      return;
    }
    delivery.current = (copied) => {
      if (id !== task.current) return;
      if (docked) clipboardJob.dismiss();
      if (copied) {
        setMessage("Copied " + format.toUpperCase() + " to the clipboard.");
        return;
      }
      setMessage("Clipboard unavailable. Select the preview for manual copy.");
      requestAnimationFrame(() => {
        if (
          task.current === id &&
          (!docked || document.activeElement === document.body)
        )
          box.current?.select();
      });
    };
    let request: Promise<void>;
    try {
      request =
        plain === undefined
          ? navigator.clipboard.writeText(output.text)
          : navigator.clipboard.write([
              new ClipboardItem({
                "text/html": new Blob([output.text], { type: "text/html" }),
                "text/plain": new Blob([plain], { type: "text/plain" }),
              }),
            ]);
    } catch (error) {
      request = Promise.reject(error);
    }
    settle(request, finish, delivery);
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
  const body = (
    <>
      {docked && <p className="copy-destination">{docked.label}</p>}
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
        <button disabled={disabled} onClick={() => run(false)}>
          Preview copy
        </button>
        <button disabled={pending || disabled} onClick={() => run(true)}>
          Copy selection
        </button>
        {preview && <button onClick={clear}>Clear preview</button>}
      </div>
      {disabled && (
        <p role="status">
          Finish editing or reviewing the paste to copy this selection.
        </p>
      )}
      {preview && (
        <>
          <p>
            {preview.rows} {preview.rows === 1 ? "row" : "rows"} ×{" "}
            {preview.columns} {preview.columns === 1 ? "column" : "columns"} ·{" "}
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
      <p>
        {format === "json" ? (
          "Raw JSON retains types. JSON preserves text without a prefix."
        ) : (
          <>
            {format === "html"
              ? "The preview contains HTML markup. Copy also includes tab-separated text. "
              : "Quoted multiline fields need a compatible reader. "}
            {safe
              ? "An apostrophe protects formula-like text, including copied source."
              : "Some apps may run formula-like text when pasted."}
          </>
        )}
        {!source && " Cached formula results are unverified."}
      </p>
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
    </>
  );
  return docked ? (
    <div className="copy-options dattam-controls">{body}</div>
  ) : (
    <details
      className="copy-options dattam-controls"
      onToggle={(e) => {
        if (!e.currentTarget.open) clear();
      }}
    >
      <summary>Copy options</summary>
      {body}
    </details>
  );
}
