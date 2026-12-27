import { FolderOpen } from "lucide-react";
import { useRef, useState } from "react";
import {
  baseline,
  parseSummary,
  totals,
  type Summary,
} from "../../inventory/external/summary";
import { browserEnvironment } from "./browser";
import {
  parseSourceReport,
  type SourceReport,
} from "../../inventory/external/source-summary";
import { SourceResults } from "./SourceResults";
import { FormulaResults } from "./FormulaResults";
import "./formula-checks.css";
declare const __RECORDED_GRID__: boolean;
declare const __RECORDED_SOURCES__: boolean;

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
  const example = useRef<HTMLButtonElement>(null);
  const sources = useRef<HTMLButtonElement>(null);
  const picker = useRef<HTMLInputElement>(null);
  const [report, setReport] = useState<Summary | SourceReport>();
  const [version, reset] = useState(0);
  const [tag, pick] = useState("");
  const [filter, select] = useState("");
  const [error, setError] = useState("");
  const [busy, reading] = useState(false);
  const available =
    report?.mode === "sources"
      ? baseline.filter((s) => report.suites.some((x) => x.name === s.name))
      : (report?.suites ?? baseline);
  const calc =
    report?.mode === "sources" &&
    (!filter || filter === "libreoffice") &&
    report.suites.some((s) => s.flat);
  const rows = available.filter((s) => !filter || s.name === filter);
  const totalsForView = totals(rows);
  const skips = new Map<string, number>();
  for (const suite of rows)
    for (const [reason, n] of Object.entries(suite.skips))
      skips.set(reason, (skips.get(reason) ?? 0) + n);
  const current = browserEnvironment();
  async function load(file?: File, originals = false) {
    reading(true);
    try {
      // Only a deliberate request for the host's public example performs a
      // fetch. Picking a report always stays local, including invalid input.
      let input: Blob;
      if (file) input = file;
      else {
        const response = await fetch(
          originals
            ? "/demos/benchmarks/sources.json"
            : "/demos/benchmarks/recorded.json",
          {
            mode: "same-origin",
            cache: "no-store",
          },
        );
        if (!response.ok) throw Error();
        input = await response.blob();
      }
      if (input.size > 2 * 1024 * 1024) throw Error();
      const value = await input.text();
      // A file picker accepts either type of aggregate. Each built-in
      // recording must agree with the button that was activated.
      const parsed =
        originals || (file && JSON.parse(value)?.mode === "sources")
          ? parseSourceReport(value)
          : parseSummary(value);
      if (!file && parsed.mode !== (originals ? "sources" : "replay"))
        throw Error();
      if (
        !file &&
        (sources.current === document.activeElement ||
          example.current === document.activeElement)
      )
        opener.current?.focus({ preventScroll: true });
      pick("");
      reset((v) => v + 1);
      setReport(parsed);
      select("");
      setError("");
    } catch {
      setError(
        !file
          ? "Could not open the recorded run. Try Open summary with a local report."
          : "Choose a valid GRID v1 compatibility summary up to 2 MiB. The previous view is unchanged.",
      );
    } finally {
      reading(false);
    }
  }
  const suiteChoice = (
    <div className="formula-suite">
      <label htmlFor="suite-choice">Test suite</label>
      <select
        id="suite-choice"
        value={filter}
        onChange={(event) => {
          select(event.currentTarget.value);
          pick("");
        }}
      >
        <option value="">All suites ({available.length})</option>
        {available.map((s) => (
          <option key={s.name} value={s.name}>
            {labels[s.name]}
          </option>
        ))}
      </select>
    </div>
  );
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
          {typeof __RECORDED_GRID__ !== "undefined" &&
            __RECORDED_GRID__ &&
            !report && (
              <button
                type="button"
                ref={example}
                className="run"
                aria-disabled={busy}
                onClick={() => {
                  if (!busy) void load();
                }}
              >
                View recorded run
              </button>
            )}
          {typeof __RECORDED_SOURCES__ !== "undefined" &&
            __RECORDED_SOURCES__ &&
            !report && (
              <button
                type="button"
                ref={sources}
                aria-disabled={busy}
                onClick={() => {
                  if (!busy) void load(undefined, true);
                }}
              >
                Compare originals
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
        {report?.mode === "sources"
          ? "Compare what Dattam opens directly with what it opens after Excel resaves the same workbook. Formula accuracy is measured separately."
          : report?.mode === "replay"
            ? "Compare Dattam’s calculated values with Excel for Windows. Exact matches require the same value and type."
            : "Excel for Windows recalculated these files for the GRID benchmark. This inventory counts test inputs. Open a run to see Dattam’s results."}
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
          {report.build.dirty && " · Local changes"} ·{" "}
          {report.mode === "inventory"
            ? "Reference inventory"
            : report.mode === "sources"
              ? "Original file comparison"
              : "Recorded replay"}
        </p>
      )}
      {report?.mode === "sources" ? (
        <SourceResults
          key={version}
          report={report}
          filter={filter}
          labels={labels}
          suiteChoice={suiteChoice}
        />
      ) : report?.mode === "replay" ? (
        <FormulaResults
          key={version}
          labels={labels}
          report={report}
          filter={filter}
          suiteChoice={suiteChoice}
          tag={tag}
          pick={pick}
        />
      ) : (
        <>
          <div className="formula-controls">{suiteChoice}</div>
          <p aria-live="polite" className="formula-total">
            <strong>{number(totalsForView.eligible)}</strong> eligible cases
            across <strong>{number(totalsForView.files)}</strong> workbooks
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
                    <td className="wide-count">
                      {number(s.rows - s.eligible)}
                    </td>
                    <td>{number(s.eligible)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
      {report?.mode !== "sources" && (
        <>
          <p>
            {tag && "Across the selected suites, "}
            {number(totalsForView.excluded)} of {number(totalsForView.rows)}{" "}
            cases are excluded. {number(totalsForView.spills)} eligible cases
            spill into multiple cells.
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
        </>
      )}
      <details>
        <summary>
          {report?.mode === "sources"
            ? "Check original files locally"
            : report?.mode === "replay"
              ? "Run this comparison locally"
              : "Run the inventory locally"}
        </summary>
        <p>
          Set DATTAM_GRID_DIR to the pinned checkout.{" "}
          {report?.mode === "sources" &&
            "Set DATTAM_SOURCES_DIR to the parent folder of the original checkouts. "}
          {calc && "Set DATTAM_SOFFICE to your local LibreOffice executable. "}
          Save the command output as a JSON file and select Open summary. Files
          stay on this device.
        </p>
        <code>
          npm run --silent bench:compatibility -- {report?.mode ?? "inventory"}
          {rows.length === baseline.length
            ? ""
            : " " + rows.map((s) => s.name).join(" ")}
          {report?.mode === "sources" && report.suites[0].assertions
            ? calc
              ? " --assertions --calc"
              : " --assertions"
            : ""}
        </code>
      </details>
      <footer>
        Reference counts and comparisons adapted from the{" "}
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
