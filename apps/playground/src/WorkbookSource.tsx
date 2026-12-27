import { CompatibilityReview } from "./CompatibilityReview";
import { useSyncExternalStore } from "react";
import { sheetLabels, visibleSheets } from "@dattum/core";
import { columnLabels } from "./column-labels";
import { address, type Workbook } from "@dattum/core";
import { InspectFile } from "./FileContents";
import { originalHiddenCount, type ImportedSession } from "./local-xlsx";
import { originalRangeReview } from "./worksheet-range-review";
import "./workbook-source.css";

/** Show observed source metadata beside the original download. A dialect is
 * visible in the XML. The edition and verification status are independent. */
export function WorkbookSource({
  session,
  onLocate,
}: {
  session: ImportedSession;
  onLocate?: () => void;
}) {
  const { dialect, declaration, observedParts } = session;
  // A pivot cache has two owners. Count its path once and show both
  // relationships without treating either file-local ID as a global key.
  const parts = new Map<string, (typeof observedParts)[number][]>();
  for (const link of observedParts) {
    const group = parts.get(link.path);
    if (group) group.push(link);
    else parts.set(link.path, [link]);
  }
  const count = parts.size;
  const hidden = originalHiddenCount(session.workbook);
  const partSummary = count + (count === 1 ? " source part" : " source parts");
  return (
    <div className="workbook-source" role="group" aria-label="Source workbook">
      <strong>XLSX {dialect === "strict" ? "Strict" : "Transitional"}</strong>
      <div>
        {declaration === "undeclared"
          ? "No declaration"
          : "Declared by workbook"}{" "}
        · Edition unknown
      </div>
      {hidden > 0 && (
        <p>
          <strong>
            The original contains {hidden} hidden{" "}
            {hidden === 1 ? "worksheet" : "worksheets"}.
          </strong>{" "}
          Anyone with the file can read that data. You can download the
          original, but no copy with edits.
        </p>
      )}
      {session.activeSheetId !== undefined && (
        <OpeningTab session={session} onLocate={onLocate} />
      )}
      {session.sheetDimensions && (
        <OriginalRange session={session} onLocate={onLocate} />
      )}
      {session.compatibility && (
        <CompatibilityReview report={session.compatibility} />
      )}
      {/* Part names and relationship IDs can contain worksheet labels. */}
      {hidden > 0 ? (
        <div>{partSummary}</div>
      ) : (
        <details>
          <summary>{partSummary}</summary>
          <p>
            These are the parts read from the original file. Their names do not
            establish conformance.
          </p>
          <ol>
            {[...parts].map(([path, links]) => (
              <li key={path}>
                <bdi>{path}</bdi>
                {links.map(({ owner, id, type }) => (
                  <small key={JSON.stringify([owner, id])}>
                    {type.slice(type.lastIndexOf("/") + 1)} · <bdi>{id}</bdi>
                    {links.length > 1 && (
                      <>
                        {" "}
                        from <bdi>{owner}</bdi>
                      </>
                    )}
                  </small>
                ))}
              </li>
            ))}
          </ol>
        </details>
      )}
      <TableSources workbook={session.workbook} />
      {session.pivot && (
        <PivotSource workbook={session.workbook} pivot={session.pivot} />
      )}
      {session.inspect && (
        <InspectFile session={session} inspect={session.inspect} />
      )}
    </div>
  );
}

/** Show discrepancies immediately. Matching reports stay compact until the
 * user asks for details. Keep disclosure and focus local to this import. */
function OriginalRange({
  session,
  onLocate,
}: {
  session: ImportedSession;
  onLocate?: () => void;
}) {
  const { presenter } = session;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
    presenter.getSnapshot,
  );
  const report = originalRangeReview(session, state);
  if (!report) return null;
  return (
    <details
      key={session.importId + "-" + state.sheetId}
      className="source-range"
      open={report.initiallyOpen}
    >
      <summary>
        Original range · <bdi>{report.name}</bdi>
      </summary>
      <div>
        <dl>
          <div>
            <dt>Saved range</dt>
            <dd>{report.saved}</dd>
          </div>
          <div>
            <dt>Cell records</dt>
            <dd>{report.records}</dd>
          </div>
        </dl>
        {report.detail && <p>{report.detail}</p>}
        {report.goTo && (
          <button
            type="button"
            onClick={() => {
              if (report.goTo?.(session)) onLocate?.();
            }}
          >
            Go to {report.target}
          </button>
        )}
      </div>
    </details>
  );
}

/** Describe the immutable source tab even when the user has moved on. */
function OpeningTab({
  session,
  onLocate,
}: {
  session: ImportedSession;
  onLocate?: () => void;
}) {
  const { activeSheetId, workbook, presenter } = session;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
    presenter.getSnapshot,
  );
  const sheets = visibleSheets(workbook);
  const target = sheets.find((s) => s.id === activeSheetId);
  if (!target || !visibleSheets(state.book).some((s) => s.id === target.id))
    return null;
  const label = sheetLabels(sheets)(target);
  return (
    <div className="opening-tab">
      Original opens on <bdi>{label}</bdi>
      {target.id !== state.sheetId && (
        <button
          type="button"
          disabled={state.mode !== "navigate"}
          onClick={() => {
            if (
              presenter.isDisposed() ||
              presenter.getSnapshot() !== state ||
              state.mode !== "navigate"
            )
              return;
            presenter.activate(target.id);
            onLocate?.();
          }}
        >
          Go to <bdi>{label}</bdi>
        </button>
      )}
    </div>
  );
}

/** Use only the bindings verified on import. Unrecognized table definitions
 * still appear in the part list and the loss report. */
function TableSources({ workbook }: { workbook: Workbook }) {
  const tables = workbook.tables;
  const sheets = visibleSheets(workbook);
  const labelSheet = sheetLabels(sheets);
  if (!tables?.length) return null;
  const shown = tables.filter((t) => sheets.some((s) => s.id === t.sheetId));
  const hidden = tables.length - shown.length;
  if (!shown.length)
    return (
      <p>
        {hidden} {hidden === 1 ? "table" : "tables"} on hidden worksheets
      </p>
    );
  return (
    <details>
      <summary>
        {tables.length} {tables.length === 1 ? "table" : "tables"}
        {hidden > 0 && " · " + hidden + " on hidden worksheets"}
      </summary>
      <ol>
        {shown.map((t) => {
          const sheet = sheets.find((s) => s.id === t.sheetId)!;
          const end = address({
            row: t.row + t.rows - 1,
            column: t.column + t.columns - 1,
          });
          const rows = t.rows - 1;
          const label = columnLabels(t.fields, address(t), "literal");
          return (
            <li className="source-table" key={t.name}>
              <strong>
                <bdi>{t.name}</bdi>
              </strong>
              <small>
                <bdi>{labelSheet(sheet, address(t) + ":" + end)}</bdi> · {rows}{" "}
                {rows === 1 ? "record" : "records"}
              </small>
              {t.product && (
                <div>
                  <bdi>
                    {label(t.product.field) +
                      " = " +
                      label(t.product.left) +
                      " × " +
                      label(t.product.right)}
                  </bdi>
                </div>
              )}
            </li>
          );
        })}
      </ol>
    </details>
  );
}

/** The layout belongs to the source file. No refresh runs on local edits. */
function PivotSource({
  workbook,
  pivot,
}: {
  workbook: Workbook;
  pivot: NonNullable<ImportedSession["pivot"]>;
}) {
  const sheets = visibleSheets(workbook);
  const labelSheet = sheetLabels(sheets);
  const source = sheets.find((s) => s.id === pivot.sourceSheetId);
  const report = sheets.find((s) => s.id === pivot.sheetId);
  if (!source || !report) return <p>1 PivotTable uses a hidden worksheet</p>;
  const { row, column, value } = pivot.definition;
  return (
    <details>
      <summary>1 PivotTable</summary>
      <strong>
        <bdi>{"Sum of " + value}</bdi>
      </strong>
      <small>
        Source · <bdi>{labelSheet(source, pivot.range)}</bdi>
      </small>
      <small>
        Report · <bdi>{labelSheet(report)}</bdi>
      </small>
      <small>
        Rows · <bdi>{row}</bdi>
      </small>
      <small>
        Columns · <bdi>{column}</bdi>
      </small>
      <p>
        This report reflects the original file. Local edits do not refresh it.
      </p>
    </details>
  );
}
