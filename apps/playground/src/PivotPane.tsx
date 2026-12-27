import {
  createWorksheetPivot,
  type PivotCell,
  type PivotDefinition,
  type PivotDetails,
  type SourceRecord,
  type WorkbookPresenter,
  type WorksheetPivot,
  type WorksheetPivotReport,
} from "@dattam/core";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { initialPivot } from "./pivot-settings";
import { PivotFields, PivotMatrix, PivotRecords } from "./WorksheetPivotReport";
import { suggestedRange } from "./WorksheetList";
import { WorksheetPane } from "./WorksheetPane";
import "./worksheet-data.css";
import "./worksheet-pivot.css";

type State = ReturnType<WorkbookPresenter["getSnapshot"]>;
type Props = {
  presenter: WorkbookPresenter;
  sample: boolean;
  close: () => void;
  reveal: () => void;
};
const message = (e: unknown) =>
  e instanceof Error ? e.message : "Check the data source.";

/** Bind only after the user confirms a range. Changing sheets retires both
 * the report and its detail buttons, even if the sheet names match. */
export function PivotPane(props: Props) {
  const { presenter, close } = props;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  return (
    <WorksheetPane title="Pivot table" close={close}>
      <SheetPivot key={state.sheetId} {...props} state={state} />
    </WorksheetPane>
  );
}

type Binding = {
  pivot: WorksheetPivot;
  definition: PivotDefinition;
  report?: WorksheetPivotReport;
  error?: string;
};

function SheetPivot({
  presenter,
  sample,
  state,
  reveal,
}: Props & { state: State }) {
  const sheet = state.book.sheets.find((s) => s.id === state.sheetId)!;
  const tables = state.book.tables?.filter((t) => t.sheetId === sheet.id) ?? [];
  const [name, choose] = useState("");
  const table = tables.find((t) => t.name === name);
  const [custom, edit] = useState<string>();
  const [error, warn] = useState("");
  const [binding, open] = useState<Binding>();
  const input = useRef<HTMLInputElement>(null);
  const picker = useRef<HTMLSelectElement>(null);
  const range = custom ?? suggestedRange(state, sample);
  useLayoutEffect(() => binding?.pivot.dispose, [binding]);
  const idle = state.mode === "navigate";
  if (binding)
    return (
      <Report
        binding={binding}
        idle={idle}
        reveal={reveal}
        sheet={sheet.name}
        change={() => {
          open(undefined);
          warn("");
          requestAnimationFrame(() =>
            (input.current ?? picker.current)?.focus(),
          );
        }}
      />
    );
  return (
    <form
      className="worksheet-data pivot-source"
      onSubmit={(event) => {
        event.preventDefault();
        try {
          if (!idle || state !== presenter.getSnapshot())
            throw Error("Check the range after finishing your edit.");
          const pivot = createWorksheetPivot(
            presenter,
            table ? { table: table.name } : { range: range.trim() },
          );
          const definition = initialPivot(pivot.fields);
          try {
            open({ pivot, definition, report: pivot.refresh(definition) });
          } catch (error) {
            // A suggested axis can have too many keys. Keep the editor available
            // so the user can choose different fields without rebuilding the source.
            open({ pivot, definition, error: message(error) });
          }
        } catch (e) {
          warn(message(e));
        }
      }}
    >
      <p>
        Summarize data from <strong>{sheet.name}</strong>.
      </p>
      {!!tables.length && (
        <label>
          Pivot source
          <select
            ref={picker}
            aria-label="Pivot source"
            value={table?.name ?? ""}
            onChange={(e) => {
              choose(e.target.value);
              warn("");
            }}
          >
            <option value="">Worksheet range</option>
            {tables.map((t) => (
              <option key={t.name} value={t.name}>
                {t.name}
              </option>
            ))}
          </select>
        </label>
      )}
      {!table && (
        <label>
          Source range
          <input
            ref={input}
            type="text"
            value={range}
            placeholder="A1:D20"
            onChange={(e) => {
              edit(e.target.value);
              warn("");
            }}
          />
        </label>
      )}
      <small>
        {table
          ? "All records in this table are included."
          : "Include the header row and leave out totals."}{" "}
        This local report stays out of the XLSX download.
      </small>
      {error && <p role="alert">{error}</p>}
      <div className="pane-actions">
        <button className="pane-primary" disabled={!idle || (!table && !range)}>
          Create pivot table
        </button>
      </div>
    </form>
  );
}

type Drill = {
  cell: PivotCell;
  page: PivotDetails;
  offset: number;
  title: string;
};

function Report({
  binding,
  idle,
  change,
  reveal,
  sheet,
}: {
  binding: Binding;
  idle: boolean;
  change: () => void;
  reveal: () => void;
  sheet: string;
}) {
  const { pivot } = binding;
  const [report, show] = useState(binding.report);
  const [error, warn] = useState(binding.error);
  const [fields, configure] = useState(!report);
  const [page, move] = useState({ top: 0, left: 0 });
  const [drill, inspect] = useState<Drill>();
  const definition = report?.definition ?? binding.definition;
  const stale = !!report && pivot.stale(report);
  const viewing = !stale && drill;
  const heading = useRef<HTMLHeadingElement>(null);
  const title =
    (definition.aggregate === "sum" ? "Sum" : "Count") +
    " of " +
    definition.value;
  function focus() {
    requestAnimationFrame(() => {
      const el = heading.current;
      el?.focus({ preventScroll: true });
      el?.scrollIntoView({ block: "nearest" });
    });
  }
  useLayoutEffect(() => {
    focus();
  }, []);
  function refresh(settings: PivotDefinition) {
    try {
      show(pivot.refresh(settings));
      if (fields) move({ top: 0, left: 0 });
      configure(false);
      inspect(undefined);
      warn("");
      focus();
    } catch (e) {
      warn(message(e));
    }
  }
  function details(cell: PivotCell, title: string, offset = 0) {
    try {
      inspect({
        cell,
        title,
        offset,
        page: pivot.details(report!, cell, offset),
      });
      warn("");
      if (!drill) focus();
    } catch (e) {
      warn(message(e));
    }
  }
  function jump(record: SourceRecord) {
    try {
      drill!.page.jump(record);
      inspect(undefined);
      warn("");
      reveal();
    } catch (e) {
      warn(message(e));
    }
  }
  const filter = report?.definition.filter;
  return (
    <div className="worksheet-data pivot-report">
      <div className="pivot-actions">
        <small>
          {sheet} · {pivot.range} · {pivot.records.toLocaleString("en-US")}{" "}
          {pivot.records === 1 ? "row" : "rows"}
        </small>
        <button type="button" onClick={change} disabled={!idle}>
          Change source
        </button>
      </div>
      <small>
        XLSX downloads include the source, without this local report.
      </small>
      <div className="pivot-actions">
        <h3 ref={heading} tabIndex={-1}>
          {viewing ? viewing.title : fields && !stale ? "Pivot fields" : title}
        </h3>
        {viewing ? (
          <button
            type="button"
            onClick={() => {
              inspect(undefined);
              focus();
            }}
          >
            Back to report
          </button>
        ) : (
          <>
            {!fields && !stale && (
              <button
                type="button"
                disabled={!idle}
                onClick={() => {
                  configure(true);
                  warn("");
                  focus();
                }}
              >
                Fields
              </button>
            )}
            {(!fields || stale) && (
              <button
                type="button"
                disabled={!idle}
                onClick={() => refresh(definition)}
              >
                Refresh
              </button>
            )}
          </>
        )}
      </div>
      {stale && (
        <p role="status">Source changed. Refresh to see current results.</p>
      )}
      {error && <p role="alert">{error}</p>}
      {fields && !stale ? (
        <PivotFields
          pivot={pivot}
          initial={definition}
          report={report}
          idle={idle}
          apply={refresh}
          cancel={() => {
            if (report) {
              configure(false);
              warn("");
              focus();
            } else change();
          }}
        />
      ) : (
        report &&
        (viewing ? (
          <PivotRecords
            pivot={pivot}
            report={report}
            page={viewing.page}
            offset={viewing.offset}
            disabled={!idle}
            turn={(offset) => details(viewing.cell, viewing.title, offset)}
            jump={jump}
          />
        ) : (
          <>
            {filter && (
              <p className="pivot-filter">
                {filter.field} = {report.label(filter.field, filter.equals)}
              </p>
            )}
            <PivotMatrix
              page={page}
              move={move}
              report={report}
              disabled={!idle || stale}
              details={details}
            />
            <small>
              Local report · Select a value to see its source rows. Blank values
              are excluded from sums and counts.
            </small>
          </>
        ))
      )}
    </div>
  );
}
