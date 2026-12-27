import { FolderOpen } from "lucide-react";
import { useRef, useState } from "react";
import {
  baseline,
  parseSummary,
  totals,
  type Summary,
} from "../../inventory/external/summary";
import { browserEnvironment } from "./browser";
import "./formula-checks.css";

const labels = {
  "fast-formula-parser": "fast-formula-parser",
  gnumeric: "Gnumeric",
  hyperformula: "HyperFormula",
  ironcalc: "IronCalc",
  "ironcalc-unit": "IronCalc unit tests",
  libreoffice: "LibreOffice Calc",
  poi: "Apache POI",
  univer: "Univer",
};
const reasons: Record<string, string> = {
  volatile: "Volatile formula",
  "volatile-precedent": "Volatile input",
  environment: "Machine or session dependent",
  "excel-read-as-user-function": "Read as a user function",
  "excel-lacks-function": "Function outside Excel",
  "excel-dropped-formula": "Formula removed by Excel",
  "excel-unstable": "Unstable Excel result",
};
const number = (n: number) => n.toLocaleString("en-US");

/** Read developer-generated aggregates only. The full reference workbooks stay
 * on the machine that runs the CLI, even when the viewer is served elsewhere. */
export function FormulaChecks() {
  const opener = useRef<HTMLButtonElement>(null);
  const picker = useRef<HTMLInputElement>(null);
  const [report, setReport] = useState<Summary>();
  const [filter, select] = useState("");
  const [error, setError] = useState("");
  const [busy, reading] = useState(false);
  const available = report?.suites ?? baseline;
  const rows = available.filter((s) => !filter || s.name === filter);
  const totalsForView = totals(rows);
  const skips = new Map<string, number>();
  for (const suite of rows)
    for (const [reason, n] of Object.entries(suite.skips))
      skips.set(reason, (skips.get(reason) ?? 0) + n);
  const current = browserEnvironment();
  async function load(file: File) {
    reading(true);
    try {
      if (file.size > 2 * 1024 * 1024) throw Error();
      const parsed = parseSummary(await file.text());
      setReport(parsed);
      select("");
      setError("");
    } catch {
      setError(
        "Choose a valid GRID v1 compatibility summary up to 2 MiB. The previous view is unchanged.",
      );
    } finally {
      reading(false);
    }
  }
  return (
    <section
      className="bench formula-checks"
      aria-labelledby="formula-checks-title"
    >
      <div className="formula-checks-top">
        <h1 id="formula-checks-title">Excel formula tests</h1>
        <div>
          {report && (
            <button
              disabled={busy}
              onClick={() => {
                opener.current?.focus();
                setReport(undefined);
                select("");
                setError("");
              }}
            >
              Show reference
            </button>
          )}
          <input
            hidden
            ref={picker}
            type="file"
            accept=".json,application/json"
            aria-label="Compatibility summary"
            disabled={busy}
            onChange={(e) => {
              const file = e.target.files?.[0];
              e.target.value = "";
              if (file) void load(file);
            }}
          />
          <button
            ref={opener}
            aria-disabled={busy}
            onClick={() => {
              if (!busy) picker.current?.click();
            }}
          >
            <FolderOpen size={17} aria-hidden="true" />
            {busy ? "Reading…" : "Open summary"}
          </button>
        </div>
      </div>
      <p>
        Excel for Windows recalculated these files for the GRID benchmark. The
        inventory counts test inputs. Dattam has no formula score in this view.
      </p>
      {error && <p role="alert">{error}</p>}
      {report && (
        <p className="formula-build">
          {report.build.revision &&
          report.build.revision === current.revision &&
          !current.dirty &&
          !report.build.dirty &&
          current.lockHash === report.build.lockHash
            ? "Current build"
            : "Historical build"}{" "}
          · {report.build.revision?.slice(0, 8) ?? "Unknown revision"}
          {report.build.dirty && " · Local changes"} · Reference inventory
        </p>
      )}
      <div className="formula-controls">
        <label htmlFor="suite-choice">Test suite</label>
        <select
          id="suite-choice"
          value={filter}
          onChange={(event) => select(event.currentTarget.value)}
        >
          <option value="">All suites ({available.length})</option>
          {available.map((s) => (
            <option key={s.name} value={s.name}>
              {labels[s.name]}
            </option>
          ))}
        </select>
      </div>
      <p aria-live="polite" className="formula-total">
        <strong>{number(totalsForView.eligible)}</strong> eligible cases across{" "}
        <strong>{number(totalsForView.files)}</strong> workbooks
      </p>
      <div className="results">
        <table aria-label="Excel reference cases">
          <thead>
            <tr>
              <th>Suite</th>
              <th>Files</th>
              <th className="wide-count">Cases</th>
              <th className="wide-count">Excluded</th>
              <th>Eligible</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((s) => (
              <tr key={s.name}>
                <th scope="row">{labels[s.name]}</th>
                <td>{number(s.files)}</td>
                <td className="wide-count">{number(s.rows)}</td>
                <td className="wide-count">{number(s.rows - s.eligible)}</td>
                <td>{number(s.eligible)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p>
        {number(totalsForView.excluded)} of {number(totalsForView.rows)} cases
        are excluded. {number(totalsForView.spills)} eligible cases spill into
        multiple cells.
        {!!totalsForView.withoutCases && (
          <>
            {" "}
            Files without formula cases still count toward file loading (
            {totalsForView.withoutCases}).
          </>
        )}
      </p>
      <details>
        <summary>Why cases are excluded</summary>
        <dl>
          {Array.from(skips, ([reason, n]) => (
            <div key={reason}>
              <dt>{reasons[reason]}</dt>
              <dd>{number(n)}</dd>
            </div>
          ))}
        </dl>
      </details>
      <details>
        <summary>Run the inventory locally</summary>
        <p>
          Set DATTAM_GRID_DIR to the pinned checkout. Save the command output as
          a JSON file and select Open summary. Files stay on this device.
        </p>
        <code>
          npm run --silent bench:compatibility -- inventory
          {rows.length === baseline.length
            ? ""
            : " " + rows.map((s) => s.name).join(" ")}
        </code>
      </details>
      <footer>
        Reference counts adapted from the{" "}
        <a href="https://github.com/GRID-is/spreadsheet-benchmark/tree/7b6278e39e38453a0420d5c0b3786ca860f3064d">
          GRID Spreadsheet Benchmark v1
        </a>{" "}
        under{" "}
        <a href="https://creativecommons.org/licenses/by/4.0/">CC BY 4.0</a>.
        Excel 16.0 build 20527. Each suite retains its own license.
      </footer>
    </section>
  );
}
