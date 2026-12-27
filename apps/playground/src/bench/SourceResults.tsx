import { FlatResults } from "./FlatResults";
import { FormulaEvidence } from "./FormulaEvidence";
import type { ReactNode } from "react";
import type { Suite } from "../../inventory/external/grid";
import type { SourceReport } from "../../inventory/external/source-summary";
import { origins } from "../../inventory/external/origins";
import { sourceView } from "./source-view";

const number = (n: number) => n.toLocaleString("en-US");
const kinds = {
  xlsx: "XLSX",
  xls: "XLS",
  fods: "FODS",
  generated: "Generated",
};
const labelsByState = {
  outside: "No direct test",
  loaded: "Opened",
  warnings: "Warnings",
  restricted: "Restricted",
  "restricted-warnings": "Restricted with warnings",
  unsupported: "Unsupported",
  corrupt: "Reported corrupt",
  limit: "Reader limit",
  conflict: "Conflict",
  protected: "Protected",
  timeout: "Timed out",
  terminated: "Interrupted",
};

export function SourceResults({
  report,
  filter,
  suiteChoice,
  labels,
}: {
  report: SourceReport;
  filter: string;
  suiteChoice: ReactNode;
  labels: Record<Suite, string>;
}) {
  const view = sourceView(report.suites, filter);
  const calc = view.rows.find((r) => r.flat)?.flat;
  const origin =
    view.rows.length === 1 ? origins[view.rows[0].name] : undefined;
  const title = (name: Suite, kind: keyof typeof kinds) => (
    <th scope="row">
      {labels[name]}
      <small>{kinds[kind]}</small>
    </th>
  );
  return (
    <>
      <div className="formula-controls">{suiteChoice}</div>
      <p className="formula-total" aria-live="polite">
        {view.originals > 0 ? (
          <>
            <strong>
              {number(view.opened)} of {number(view.originals)}
            </strong>{" "}
            original XLSX files opened.{" "}
            <strong>
              {number(view.paired)} of {number(view.originals)}
            </strong>{" "}
            Excel copies opened.
          </>
        ) : (
          <>
            {" "}
            <strong>
              {number(view.copies)} of {number(view.files)}
            </strong>{" "}
            Excel copies opened.
          </>
        )}
      </p>
      <p className="formula-note">
        {view.originals > 0 ? (
          <>
            {view.onlyCopy || view.onlyOriginal
              ? `Original only · ${number(view.onlyOriginal)}. Excel copy only · ${number(view.onlyCopy)}.`
              : view.opened
                ? "The same XLSX files opened before and after Excel resaved them."
                : "Dattum could not open either version of these XLSX files."}{" "}
            {view.files !== view.originals &&
              `Across all input types, ${number(view.copies)} of ${number(view.files)} Excel copies opened.`}
          </>
        ) : origin && "generated" in origin ? (
          `These files were generated from ${origin.generated}. There is no original workbook to open.`
        ) : (
          <>
            {view.fods > 0 &&
              `GRID converted ${number(view.fods)} Flat OpenDocument sheets to XLSX before Excel resaved them. `}
            {view.generated > 0 &&
              `This selection includes ${number(view.generated)} workbooks generated from test code. Only the Excel copies of those files are available for this comparison.`}
          </>
        )}
      </p>
      <div className="results source-files">
        <table aria-label="Original and resaved workbooks">
          <thead>
            <tr>
              <th>Source</th>
              <th>Files</th>
              <th>Original</th>
              <th>Excel copy</th>
            </tr>
          </thead>
          <tbody>
            {view.groups.map((g) => (
              <tr key={g.name + g.kind}>
                {title(g.name, g.kind)}
                <td>{number(g.files)}</td>
                <td>
                  {g.kind === "xlsx" ? (
                    number(g.original)
                  ) : (
                    <span aria-label="No direct test">—</span>
                  )}
                </td>
                <td>{number(g.saved)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p className="formula-note">
        Counts include files that opened with warnings or editing restrictions.{" "}
        {view.files !== view.originals &&
          "A dash means no original XLSX was available for that row. "}
        {view.noEligible > 0 &&
          `Includes ${number(view.noEligible)} files with no eligible formula cases.`}
      </p>
      <details>
        <summary>Import outcomes</summary>
        <p className="formula-note">
          Files with an original XLSX have two outcomes. Other inputs have only
          the Excel copy result. “Reported corrupt” is the reader’s diagnosis.
          It can also indicate a gap in the reader.
        </p>
        <div className="results source-files">
          <table aria-label="Paired reader outcomes">
            <thead>
              <tr>
                <th>Source</th>
                <th>Original</th>
                <th>Excel copy</th>
                <th>Files</th>
              </tr>
            </thead>
            <tbody>
              {view.rows.flatMap((s) =>
                s.pairs.map((p) => (
                  <tr key={[s.name, p.kind, p.original, p.saved].join("/")}>
                    {title(s.name, p.kind)}
                    <td>{labelsByState[p.original]}</td>
                    <td>{labelsByState[p.saved]}</td>
                    <td>{number(p.files)}</td>
                  </tr>
                )),
              )}
            </tbody>
          </table>
        </div>
      </details>
      {report.suites[0].assertions && !(calc && view.originals === 0) && (
        <FormulaEvidence suites={view.rows} labels={labels} />
      )}
      {calc && <FlatResults summary={calc} />}
      <details>
        <summary>Source revisions and licenses</summary>
        <ul>
          {view.rows.map((s) => {
            const src = origins[s.name];
            return (
              <li key={s.name}>
                <a href={`https://github.com/${src.repo}/tree/${s.upstream}`}>
                  {labels[s.name]} · {s.upstream.slice(0, 8)}
                </a>{" "}
                · {src.license}
                <br />
                {"generated" in src
                  ? `Generated from ${src.generated}`
                  : `${src.outside} other files outside this sample in ${src.scope}`}
              </li>
            );
          })}
        </ul>
      </details>
    </>
  );
}
