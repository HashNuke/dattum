import { useState } from "react";
import type { SourceReport } from "../../inventory/external/source-summary";
import type { Suite } from "../../inventory/external/grid";
import {
  evidenceView,
  observations,
  routes,
  type Route,
} from "./evidence-view";

const number = (n: number) => n.toLocaleString("en-US");
const descriptions = {
  excel: "Compare Excel’s saved result with each source answer.",
  native:
    "Calculate the original cells in Dattum and compare with the source answer.",
  converted:
    "Calculate the Excel copy in Dattum and compare with the source answer. A changed expected cell prevents this comparison.",
  convertedExcel:
    "Calculate the Excel copy in Dattum and compare with Excel’s saved result.",
  history:
    "Compare the result saved in the original file with the result Excel saved.",
};

export function FormulaEvidence({
  suites,
  labels,
}: {
  suites: SourceReport["suites"];
  labels: Record<Suite, string>;
}) {
  const [route, choose] = useState<Route>("excel");
  const view = evidenceView(suites, route);
  return (
    <div
      role="region"
      className="formula-evidence"
      aria-label="Formula evidence"
    >
      <h2>Formula evidence</h2>
      {!view.rows.length ? (
        <p role="status">
          There is no direct formula comparison for these{" "}
          {number(view.eligible)} eligible cases.
        </p>
      ) : (
        <>
          <div className="formula-routes">
            <label>
              Compare answers
              <select
                aria-label="Compare answers"
                value={route}
                onChange={(event) => choose(event.target.value as Route)}
              >
                {Object.entries(routes).map(([key, title]) => (
                  <option key={key} value={key}>
                    {title}
                  </option>
                ))}
              </select>
            </label>
          </div>
          <p className="formula-note" aria-live="polite">
            {descriptions[route]} {number(view.available)} of{" "}
            {number(view.eligible)} eligible cases have original XLSX files.
          </p>
          <div className="results source-files">
            <table aria-label="Source formula comparisons">
              <thead>
                <tr>
                  <th>Source</th>
                  <th>Exact</th>
                  <th>Close</th>
                  <th>Different</th>
                  <th>Unscored</th>
                </tr>
              </thead>
              <tbody>
                {view.rows.map((row) => (
                  <tr key={row.name}>
                    <th scope="row">
                      {labels[row.name]}
                      <small>
                        {route === "convertedExcel"
                          ? "Excel result"
                          : route === "history" || row.name !== "poi"
                            ? "Saved cache"
                            : "Test literal"}
                      </small>
                    </th>
                    <td>{number(row.exact)}</td>
                    <td>{number(row.close)}</td>
                    <td>{number(row.different)}</td>
                    <td>{number(row.unscored)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p className="formula-note">
            Exact requires the same type and value. Close uses the benchmark
            tolerance. A saved cache is a historical observation.{" "}
            {route !== "history" &&
              route !== "excel" &&
              "Dattum calculates independently extracted cells, even for files the reader rejects."}
          </p>
          <details>
            <summary>Formula details</summary>
            <dl>
              {Object.entries(observations).map(([id, title]) => {
                const n = view.counts[id as keyof typeof observations];
                return n ? (
                  <div key={id}>
                    <dt>{title}</dt>
                    <dd>{number(n)}</dd>
                  </div>
                ) : null;
              })}
            </dl>
            {view.rows.map((r) => (
              <p key={r.name} className="formula-note">
                <strong>{labels[r.name]}</strong> · {number(r.n)} cases.{" "}
                {r.literal > 0 &&
                  `${number(r.preserved)} of ${number(r.literal)} expected cells kept the same value and type. `}
                {r.cache > 0 &&
                  `${number(r.cache)} original answers came from saved results. `}
                {r.differences > 0 && (
                  <>
                    Excel differed from {number(r.differences)} test literals.
                    On those cases Dattum matched{" "}
                    {number(r.nativeDisagreement.agree)} within tolerance,
                    differed on {number(r.nativeDisagreement.differ)} and left{" "}
                    {number(r.nativeDisagreement.unscored)} unscored using the
                    original. With the copy, the counts were{" "}
                    {number(r.copyDisagreement.agree)},{" "}
                    {number(r.copyDisagreement.differ)} and{" "}
                    {number(r.copyDisagreement.unscored)} respectively.{" "}
                  </>
                )}
                {number(r.sameFormula)} formulas matched after expanding shared
                references. {number(r.changedFormula)} changed.{" "}
                {r.missingFormula > 0 &&
                  `${number(r.missingFormula)} missing formulas. `}
                {r.unknownFormula > 0 &&
                  `${number(r.unknownFormula)} formulas unchecked. `}
                The projected inputs matched for {number(r.same)} cases, changed
                for {number(r.changed)} and remain uncertain for{" "}
                {number(r.uncertain)}.{" "}
                {r.unknown > 0 && `${number(r.unknown)} inputs unchecked. `}
                {r.interrupted > 0 &&
                  `${number(r.interrupted)} cases were interrupted. `}
                {number(r.single)} single-cell and {number(r.multi)} multi-cell
                array cases.
              </p>
            ))}
            <p className="formula-note">
              Each input check covers all projected cells in that workbook.
              Array calculations remain unscored. Single-cell caches can still
              be compared. {number(view.extra)} additional original formulas
              fall outside the reference cases. {number(view.interrupted)}{" "}
              interrupted files.
            </p>
          </details>
        </>
      )}
    </div>
  );
}
