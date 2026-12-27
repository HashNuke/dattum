import { useState, type ReactNode } from "react";
import {
  distribution,
  mergeCounts,
  rates,
  type Track,
  type Verdict,
} from "../../inventory/external/measure";
import type {
  Measurement,
  ReplayReport,
} from "../../inventory/external/summary";
import type { Suite } from "../../inventory/external/grid";

const number = (n: number) => n.toLocaleString("en-US");
const percent = (n: number) =>
  n > 0 && n < 0.00005 ? "<0.01%" : (100 * n).toFixed(2) + "%";
const reasons: Record<Verdict, string> = {
  load: "Workbook did not load",
  interrupted: "Calculation interrupted",
  unsupported: "Unsupported formula",
  syntax: "Unrecognized syntax",
  limit: "Evaluation limit",
  array: "Unverified array",
  spill: "Unverified spill",
  dependency: "Unverified dependency",
  reference: "Unverified Excel answer",
  missing: "Formula missing",
  formula: "Formula changed",
  inputs: "Workbook inputs changed",
  type: "Different type",
  value: "Different value",
  error: "Different error",
  exact: "Exact match",
  tolerance: "Additional tolerance match",
};
const fileReasons = {
  loaded: "Loaded",
  unsupported: "Unsupported workbook feature",
  limit: "Reader limit",
  conflict: "Conflicting declarations",
  corrupt: "Reader reported damaged input",
  protected: "Protected workbook",
  timeout: "Time limit",
  terminated: "Interrupted worker",
};
const entries = <T extends string>(
  hist: Partial<Record<T, number>>,
  labels: Record<T, string>,
) =>
  (Object.keys(hist) as T[])
    .sort((a, b) => hist[b]! - hist[a]!)
    .map((key) => (
      <div key={key}>
        <dt>{labels[key]}</dt>
        <dd>{number(hist[key]!)}</dd>
      </div>
    ));

/** Filter only case outcomes by function. Workbooks can contribute to
 * multiple functions, so the load denominator stays scoped to the suites. */
function view(suites: Measurement[], track: Track, tag: string) {
  const rows = suites.flatMap((s) => {
    const counts = tag ? s.functions.find((f) => f.name === tag) : s;
    return counts
      ? [
          {
            ...counts,
            name: s.name,
            loaded: s.loads.loaded ?? 0,
            files: s.files,
          },
        ]
      : [];
  });
  const stats = distribution(rows, track);
  return {
    ...stats,
    rows,
    loads: mergeCounts(suites.map((s) => s.loads)),
    files: suites.reduce((n, s) => n + s.files, 0),
    warnings: suites.reduce((n, s) => n + s.warnings, 0),
    blocked: suites.reduce((n, s) => n + s.blocked, 0),
  };
}

type Props = {
  report: ReplayReport;
  filter: string;
  labels: Record<Suite, string>;
  suiteChoice: ReactNode;
  tag: string;
  pick: (tag: string) => void;
};
/** Display a validated local measurement. Both routes use the same fixed
 * eligible population. The second isolates calculation from reader failures. */
export function FormulaResults({
  report,
  filter,
  labels,
  suiteChoice,
  tag,
  pick,
}: Props) {
  const [track, choose] = useState<Track>("file");
  const suites = report.suites.filter((s) => !filter || s.name === filter);
  const options = [
    ...new Set(suites.flatMap((s) => s.functions.map((f) => f.name))),
  ].sort();
  const result = view(suites, track, tag);
  const { environment: env } = report;
  const controls = report.suites.reduce((n, s) => n + s.changed, 0);
  return (
    <>
      <div className="formula-routes">
        {suiteChoice}
        <label>
          Calculation input
          <select
            value={track}
            onChange={(e) => choose(e.currentTarget.value as Track)}
          >
            <option value="file">Dattam XLSX reader</option>
            <option value="engine">Independent reader</option>
          </select>
        </label>
        <label>
          Function tag
          <select value={tag} onChange={(e) => pick(e.currentTarget.value)}>
            <option value="">All cases</option>
            {options.map((o) => (
              <option key={o}>{o}</option>
            ))}
          </select>
        </label>
      </div>
      <p className="formula-total" aria-live="polite">
        <strong>{number(result.exact)} exact</strong> out of{" "}
        {number(result.eligible)} eligible cases
        {" · "}
        <strong>{percent(result.strictRate)}</strong>
      </p>
      <p className="formula-note">
        {track === "file" ? (
          <>
            Dattam loaded {number(result.loads.loaded ?? 0)} of{" "}
            {number(result.files)} workbooks in the selected suites. Unreadable
            files count against the result.
          </>
        ) : (
          "The independent reader supplies cells to Dattam’s engine. This measures calculation even when Dattam can’t open the file."
        )}
      </p>
      <div className="results">
        <table aria-label="Formula results">
          <thead>
            <tr>
              <th>Suite</th>
              {!tag && track === "file" && (
                <th className="wide-count">Files read</th>
              )}
              <th>Cases</th>
              <th>Exact</th>
              <th>Rate</th>
              <th className="wide-count">With tolerance</th>
            </tr>
          </thead>
          <tbody>
            {result.rows.map((row) => {
              const r = rates(row[track], row.eligible);
              return (
                <tr key={row.name}>
                  <th scope="row">{labels[row.name]}</th>
                  {!tag && track === "file" && (
                    <td className="wide-count">
                      {number(row.loaded)} / {number(row.files)}
                    </td>
                  )}
                  <td>{number(row.eligible)}</td>
                  <td>{number(r.exact)}</td>
                  <td>{percent(r.strictRate)}</td>
                  <td className="wide-count">{number(r.close)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <p className="formula-note">
        {number(result.close)} {result.close === 1 ? "match" : "matches"} with
        tolerance ({percent(result.closeRate)}
        ).
        {result.rows.length > 1 && (
          <>
            {" "}
            Giving each of these {result.rows.length} suites equal weight yields{" "}
            {percent(result.mean)} exact.
          </>
        )}
        {tag && (
          <> GRID tags can overlap. A case counts once per selected tag.</>
        )}
      </p>
      <details>
        <summary>Result details</summary>
        <dl>{entries(result.hist, reasons)}</dl>
        {track === "file" && !tag && result.charged > result.eligible && (
          <p>
            Including {number(result.charged - result.eligible)} excluded cases
            from unreadable files gives {number(result.close)} of{" "}
            {number(result.charged)} matches with tolerance (
            {percent(result.chargedRate)}).
          </p>
        )}
        <p>
          Saved answers are changed in a second pass. Unverified spills,
          unsupported syntax and unknown dependencies receive no credit. GRID
          tags describe test inputs and may include inferred names.
        </p>
      </details>
      <details>
        <summary>Workbook loading</summary>
        <dl>{entries(result.loads, fileReasons)}</dl>
        <p>
          Of the loaded files, {number(result.warnings)} have warnings and{" "}
          {number(result.blocked)} have editing restrictions. These groups can
          overlap. Counts cover every file in the selected suites.
        </p>
      </details>
      <details>
        <summary>Run details</summary>
        <p>
          {number(controls)} stored answers changed across the full run. Typed
          equality distinguishes numbers, text, errors and booleans. The
          tolerance comparison also accepts small numeric differences and
          equivalent empty values.
        </p>
        <p>
          Started {env.started}. Elapsed time{" "}
          {(env.elapsedMs / 1000).toFixed(1)} s on Node {env.node} ·{" "}
          {env.platform} {env.arch} · {number(env.cpus)} logical CPUs ·{" "}
          {number(env.memoryMiB)} MiB. Calculation clock {report.clock}.
        </p>
        <p>
          Scoring method {report.scoring}. This is a Dattam measurement using
          Excel reference data. GRID publishes its own results and scoring
          policy.
        </p>
      </details>
    </>
  );
}
