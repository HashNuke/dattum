import { useState } from "react";
import { compareReports, limit } from "./compare";

function ms(value: number | null) {
  return value === null ? "—" : value.toFixed(3);
}
export function CompareReports() {
  const [result, setResult] = useState<ReturnType<typeof compareReports>>();
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const clear = () => {
    setResult(undefined);
    setError("");
  };
  async function compare(data: FormData) {
    clear();
    setBusy(true);
    try {
      const [before, after] = await Promise.all(
        data.getAll("report").map(async (file) => {
          if (!(file instanceof File) || file.size > limit)
            throw Error("Choose JSON files up to 2 MiB");
          return JSON.parse(await file.text()) as unknown;
        }),
      );
      setResult(compareReports(before, after));
    } catch (e) {
      setError(String(e).slice(0, 300));
    } finally {
      setBusy(false);
    }
  }
  return (
    <div className="bench">
      <h1>Compare reports</h1>
      <p>
        Choose two core runs or two large sheet runs. Files stay in this
        browser. Positive changes mean slower timings.
      </p>
      <form
        onSubmit={(e) => {
          e.preventDefault();
          void compare(new FormData(e.currentTarget));
        }}
        onChange={clear}
        onReset={clear}
      >
        <fieldset disabled={busy}>
          {["Baseline", "Candidate"].map((label) => (
            <label key={label}>
              {label}
              <input type="file" name="report" required accept=".json" />
            </label>
          ))}
          <button className="run">Compare</button>
          <button type="reset">Reset</button>
        </fieldset>
      </form>
      {error && <p role="alert">{error}</p>}
      {result && (
        <>
          <h2 role="status">{result.status}</h2>
          {[...result.issues, ...result.warnings].map((message) => (
            <p key={message}>{message}</p>
          ))}
          {!!result.rows.length && (
            <div className="results">
              <table>
                <thead>
                  <tr>
                    {[
                      "Scenario",
                      "Samples",
                      "Median ms",
                      "p95 ms",
                      "Change ms",
                      "Change %",
                    ].map((x) => (
                      <th key={x}>{x}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {result.rows.map((r) => (
                    <tr key={r.key}>
                      <td>{r.key}</td>
                      <td>
                        {r.baselineSamples} → {r.candidateSamples}
                      </td>
                      <td>
                        {ms(r.before.medianMs)} → {ms(r.after.medianMs)}
                      </td>
                      <td>
                        {ms(r.before.p95Ms)} → {ms(r.after.p95Ms)}
                      </td>
                      <td>{ms(r.deltaMs)}</td>
                      <td>{r.percent?.toFixed(1) ?? "—"}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </>
      )}
    </div>
  );
}
