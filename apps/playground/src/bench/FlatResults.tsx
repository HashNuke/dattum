import { useState } from "react";
import type { FlatSummary } from "../../inventory/external/flat-summary";
import { flatView, dispositions, ruleLabels, type Side } from "./flat-view";

const number = (n: number) => n.toLocaleString("en-US");
const comparisons = {
  excel: "Excel vs source",
  converted: "Dattam vs source",
  convertedExcel: "Dattam vs Excel",
};
const headings = {
  equal: "Equals",
  round: "Places",
  significant: "Digits",
  iserror: "Error",
};
const pairs = {
  both: "Both pass",
  excel: "Only Excel",
  converted: "Only Dattam",
  neither: "Both fail",
  unknown: "Unverified",
};

function Counts({ items }: { items: Record<string, number> }) {
  return (
    <dl>
      {Object.entries(items).map(([label, n]) =>
        n ? (
          <div key={label}>
            <dt>{label}</dt>
            <dd>{number(n)}</dd>
          </div>
        ) : null,
      )}
    </dl>
  );
}

/** Each comparator uses the literal or predicate from the original sheet.
 * Both measured results come from the converted workbook. */
export function FlatResults({ summary }: { summary: FlatSummary }) {
  const [side, change] = useState<Side>("excelRule");
  const view = flatView(summary, side);
  const details = Object.fromEntries(
    Object.entries(view.roles).map(([key, n]) => [
      dispositions[key as keyof typeof dispositions],
      n,
    ]),
  );
  return (
    <div
      role="region"
      aria-label="Calc expectations"
      className="formula-evidence flat-evidence"
    >
      <h2>Calc expectations</h2>
      <p className="formula-total">
        <strong>
          {number(view.preserved)} of {number(view.literals)} expected values
        </strong>{" "}
        were preserved in XLSX. {number(view.predicates)}{" "}
        {view.predicates === 1 ? "case checks" : "cases check"} for an error.
      </p>
      <p className="formula-note">
        The {number(view.total)} eligible cases come from Flat OpenDocument
        sheets. Both results use the Excel copy. Formula equivalence across
        formats is unknown.
      </p>
      <div className="formula-routes">
        <div className="formula-suite">
          <label htmlFor="calc-result-from">Result from</label>
          <select
            id="calc-result-from"
            value={side}
            onChange={(event) => change(event.currentTarget.value as Side)}
          >
            <option value="excelRule">Excel’s saved result</option>
            <option value="convertedRule">Dattam on Excel copy</option>
          </select>
        </div>
      </div>
      <div className="results source-files" aria-live="polite">
        <table aria-label="Original Calc rules">
          <thead>
            <tr>
              <th>Rule</th>
              <th>Pass</th>
              <th>Fail</th>
              <th>Unverified</th>
            </tr>
          </thead>
          <tbody>
            {view.rules.map((r) => (
              <tr key={r.rule}>
                <th scope="row">{ruleLabels[r.rule]}</th>
                <td>{number(r.pass)}</td>
                <td>{number(r.fail)}</td>
                <td>{number(r.unknown)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p className="formula-note">
        Calc {summary.calc} checked equality, decimal places (ROUND) and
        significant digits (ROUNDSIG). ISERROR accepts a typed error. Missing
        results and #NAME? get no credit.
      </p>
      <details>
        <summary>Compare both results</summary>
        <p className="formula-note">
          Each pair uses the same source check. Unverified means one or both
          results could not be checked.
        </p>
        <div className="results source-files">
          <table aria-label="Paired source checks">
            <thead>
              <tr>
                <th>Outcome</th>
                {view.joint.map((r) => (
                  <th key={r.rule} title={ruleLabels[r.rule]}>
                    {headings[r.rule]}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {Object.entries(pairs).map(([key, label]) => (
                <tr key={key}>
                  <th scope="row">{label}</th>
                  {view.joint.map((r) => (
                    <td key={r.rule}>{number(r[key as keyof typeof pairs])}</td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </details>
      <h3>Value and type</h3>
      <div className="results source-files">
        <table aria-label="Typed Calc comparisons">
          <thead>
            <tr>
              <th>Values</th>
              <th>Exact</th>
              <th>Close</th>
              <th>Different</th>
              <th>Unscored</th>
            </tr>
          </thead>
          <tbody>
            {view.typed.map((r) => (
              <tr key={r.key}>
                <th scope="row">{comparisons[r.key]}</th>
                <td>{number(r.exact)}</td>
                <td>{number(r.close)}</td>
                <td>{number(r.different)}</td>
                <td>{number(r.unknown)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p className="formula-note">
        Only the {number(view.literals)} literal cases appear here. Close means
        a match under GRID’s tolerance. The original rounding rules can give a
        different verdict.
      </p>
      <details>
        <summary>Case details</summary>
        <p>
          Of {number(view.total)} eligible cases, {number(view.other)} have no
          supported check. Interrupted cases · {number(view.interrupted)}.{" "}
          {number(summary.completed)} files completed and{" "}
          {number(summary.interrupted)} were interrupted.
        </p>
        <Counts items={details} />
        <h3>Unverified for {side === "excelRule" ? "Excel" : "Dattam"}</h3>
        <Counts items={view.reasons} />
        <p className="formula-note">
          The comparison accepts pairs of numbers and, for equality, nonempty
          text that can be represented in XML. A changed expected cell prevents
          scoring.
        </p>
      </details>
    </div>
  );
}
