import { useEffect, useRef, useState, type ReactNode } from "react";
import { projectWorksheet, type Cell } from "@dattam/core";
import type { XlsxImport } from "@dattam/xlsx";

type Codec = Pick<typeof import("@dattam/xlsx"), "inputLimit" | "importXlsx">;
type Session = XlsxImport & { name: string; original: ArrayBuffer };
const origin = { row: 0, column: 0 };

function useFile(codec?: Codec) {
  const [ready, setReady] = useState(codec);
  const [session, setSession] = useState<Session>();
  const [selection, select] = useState<Cell>(origin);
  const [status, setStatus] = useState("");
  const [busy, setBusy] = useState(false);
  const pending = useRef<AbortController | null>(null);
  useEffect(() => {
    let alive = true;
    if (!codec)
      void import("@dattam/xlsx").then(
        (m) => {
          if (alive) setReady(m);
        },
        () => {
          if (alive) setStatus("Could not load XLSX support. Reload to retry.");
        },
      );
    return () => {
      alive = false;
      pending.current?.abort();
      pending.current = null;
    };
  }, [codec]);
  function cancel() {
    pending.current?.abort();
    pending.current = null;
    setBusy(false);
    setStatus("Import cancelled");
  }
  async function open(file: File) {
    if (!ready) return;
    pending.current?.abort();
    const job = new AbortController();
    pending.current = job;
    setBusy(true);
    setStatus("Reading file…");
    try {
      if (file.size > ready.inputLimit)
        throw Error("Choose an XLSX file up to 32 MiB.");
      const original = await file.arrayBuffer();
      if (job.signal.aborted) return;
      setStatus("Opening workbook…");
      const result = await ready.importXlsx(original, { signal: job.signal });
      // A newer selection or cancellation always owns the visible session.
      if (pending.current !== job) return;
      setSession({ ...result, original, name: file.name });
      select(origin);
      setStatus("Opened locally");
    } catch (error) {
      if (pending.current === job)
        setStatus(
          error instanceof Error ? error.message : "Unable to read workbook",
        );
    } finally {
      if (pending.current === job) {
        pending.current = null;
        setBusy(false);
      }
    }
  }
  return {
    ready,
    session,
    selection,
    select,
    status,
    busy,
    cancel,
    open,
    close() {
      setSession(undefined);
      setStatus("");
    },
  };
}

/** Keep the last successful import alive across playground mode switches. */
export function WorkbookPanel({
  children,
  active = true,
  codec,
}: {
  children: ReactNode;
  active?: boolean;
  codec?: Codec;
}) {
  const model = useFile(codec);
  const picker = useRef<HTMLInputElement>(null);
  if (!active) return children;
  const { session, selection, select } = model;
  const view =
    session &&
    projectWorksheet(
      session.workbook,
      session.workbook.sheets[0].id,
      selection,
      { ...origin, rows: 24, columns: 12 },
    );
  return (
    <>
      <div className="file-bar">
        <input
          hidden
          type="file"
          accept=".xlsx"
          ref={picker}
          onChange={(event) => {
            const file = event.target.files?.[0];
            event.target.value = "";
            if (file) void model.open(file);
          }}
        />
        <button disabled={!model.ready} onClick={() => picker.current?.click()}>
          Open XLSX
        </button>
        {model.busy ? (
          <button onClick={model.cancel}>Cancel import</button>
        ) : (
          session && <button onClick={model.close}>Return to sample</button>
        )}
        <span role="status">
          {model.status ||
            (model.ready ? "Ready for offline use" : "Loading XLSX…")}
        </span>
      </div>
      {view && session ? (
        <section>
          <div className="work">
            <div className="bar">
              <h1>{session.name}</h1>
              <strong>{view.name}</strong>
            </div>
            <div className="dattam-viewport">
              <table
                role="grid"
                aria-readonly="true"
                className="dattam"
                aria-label={view.name}
              >
                <thead>
                  <tr>
                    <th />
                    {view.headers.map((h) => (
                      <th key={h}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {view.rows.map(({ row, cells }) => (
                    <tr key={row}>
                      <th>{row + 1}</th>
                      {cells.map(({ column, selected, text }) => (
                        <td
                          role="gridcell"
                          key={column}
                          aria-selected={selected || undefined}
                          tabIndex={selected ? 0 : -1}
                          onClick={(e) => {
                            select({ row, column });
                            e.currentTarget.focus();
                          }}
                          onKeyDown={(e) => {
                            const delta: Record<string, number[]> = {
                              ArrowLeft: [0, -1],
                              ArrowRight: [0, 1],
                              ArrowUp: [-1, 0],
                              ArrowDown: [1, 0],
                            };
                            const move = delta[e.key];
                            if (!move) return;
                            e.preventDefault();
                            e.currentTarget
                              .closest("tbody")
                              ?.rows[row + move[0]]?.cells[
                                column + move[1] + 1
                              ]?.click();
                          }}
                        >
                          {text}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
          <aside>
            <h2>Cell inspector</h2>
            <dl>
              {Object.entries(view.inspector)
                .filter(([, v]) => v !== false && v !== "")
                .map(([k, v]) => (
                  <div key={k}>
                    <dt>{k}</dt>
                    <dd>{String(v)}</dd>
                  </div>
                ))}
            </dl>
            <h3>Workbook</h3>
            <p>
              {session.workbook.sheets.length} sheets ·{" "}
              {session.decodeMs.toFixed(1)} ms to decode
            </p>
            <p>Read-only preview of A1:L24 on the first sheet.</p>
            {[...session.blocked, ...session.warnings].map((w) => (
              <p key={w}>{w}</p>
            ))}
          </aside>
        </section>
      ) : (
        children
      )}
    </>
  );
}
