import { useState, useSyncExternalStore } from "react";
import {
  createSchemaSession,
  createWorkbook,
  createSpreadsheet,
  previewImport,
  type SchemaSession,
  type StrictRecord,
} from "@dattam/core";
import { browserEnvironment, downloadJson } from "./bench/browser";
import { schemaWorkload, sortWorkload, dirtyWorkload } from "./bench/schema";

const number = { field: "stock", title: "Stock", type: "number" } as const;
function conversion() {
  return createSchemaSession({
    strict: true,
    columns: [{ ...number, type: "text" }],
    rows: ["2", "10", "unknown"].map((stock, i) => ({ id: String(i), stock })),
  });
}
function Migration() {
  const [grid] = useState(conversion);
  const state = useSyncExternalStore(grid.subscribe, grid.getState);
  const [plan, set] = useState<ReturnType<SchemaSession["previewColumn"]>>();
  const [error, show] = useState("");
  const changed = state.columns[0].type === "number";
  const unresolved = state.rows[2].stock === "unknown";
  return (
    <div data-testid="migration">
      <h2>Convert text to numbers</h2>
      <p>
        {state.columns[0].type} ·{" "}
        {state.rows.map((r) => JSON.stringify(r.stock)).join(", ")}
      </p>
      <div className="controls">
        <button
          disabled={changed}
          onClick={() => {
            show("");
            set(grid.previewColumn(number));
          }}
        >
          Preview number conversion
        </button>
        <button
          disabled={!unresolved}
          onClick={() => {
            grid.setField({ id: "2", field: "stock", value: "12" });
            set(undefined);
          }}
        >
          Resolve unknown
        </button>
        {plan?.ok && (
          <>
            <button
              onClick={() => {
                try {
                  plan.commit();
                } catch (e) {
                  show(String(e));
                }
                set(undefined);
              }}
            >
              Apply conversion
            </button>
            <button
              onClick={() => {
                plan.cancel();
                set(undefined);
              }}
            >
              Cancel conversion
            </button>
          </>
        )}
        <button
          disabled={!changed}
          onClick={() => {
            grid.undo();
            set(undefined);
          }}
        >
          Undo conversion
        </button>
      </div>
      {error && <p>{error}</p>}
      {plan && (
        <p>
          {plan.count} records ·{" "}
          {plan.ok
            ? plan.sample
                .map(
                  (row) =>
                    JSON.stringify(row.before) +
                    " → " +
                    JSON.stringify(row.after),
                )
                .join(", ")
            : plan.rejected +
              " rejected · row " +
              ((plan.errors[0].sourceRow ?? 0) + 1) +
              " · " +
              plan.errors[0].field}
        </p>
      )}
    </div>
  );
}
export function Rename({ grid }: { grid: SchemaSession }) {
  const [plan, set] = useState<ReturnType<SchemaSession["previewColumn"]>>();
  const [message, show] = useState("");
  function preview() {
    const column = grid.getState().columns.find((c) => c.field === "status");
    if (column?.type !== "singleSelect") return;
    show("");
    set(
      grid.previewColumn({
        ...column,
        options: column.options.map((o) =>
          o.id === "held"
            ? { ...o, label: o.label === "Waiting" ? "On hold" : "Waiting" }
            : o,
        ),
      }),
    );
  }
  return (
    <div className="controls">
      <button onClick={preview}>Preview label rename</button>
      {plan?.ok && (
        <>
          <span>Toggle On hold / Waiting · ID stays held</span>
          <button
            onClick={() => {
              try {
                plan.commit();
                show("Label applied");
              } catch (e) {
                show(String(e));
              }
              set(undefined);
            }}
          >
            Apply label
          </button>
          <button
            onClick={() => {
              plan.cancel();
              set(undefined);
            }}
          >
            Cancel label
          </button>
        </>
      )}
      <span>{message}</span>
    </div>
  );
}
function worksheet() {
  const workbook = createWorkbook([
    {
      id: "s",
      name: "Inventory",
      cells: [
        { row: 0, column: 0, value: "0012" },
        { row: 0, column: 1, value: "10" },
        { row: 1, column: 0, value: "0002" },
        { row: 1, column: 1, value: "2" },
      ],
    },
  ]);
  return createSpreadsheet({ workbook });
}
function Import() {
  const [source] = useState(worksheet);
  const [column, choose] = useState(1);
  const [plan, set] = useState<ReturnType<typeof previewImport>>();
  const [rows, load] = useState<readonly StrictRecord[]>();
  return (
    <>
      <h2>Map worksheet columns</h2>
      <p>
        Source rows contain text. Column A holds IDs 0012 and 0002. Column B
        holds stock 10 and 2. Import creates a separate grid. Spreadsheet values
        alone do not preserve application rules.
      </p>
      <div className="controls">
        <label>
          Stock source{" "}
          <select
            value={column}
            onChange={(e) => {
              choose(Number(e.target.value));
              set(undefined);
              load(undefined);
            }}
          >
            <option value="1">B · Stock</option>
            <option value="2">C · Blank</option>
          </select>
        </label>
        <button
          onClick={() => {
            load(undefined);
            set(
              previewImport(source, {
                sheetId: "s",
                firstRow: 0,
                rows: 2,
                idColumn: 0,
                fields: [{ column, definition: number }],
              }),
            );
          }}
        >
          Preview worksheet
        </button>
        {plan?.ok && (
          <>
            <button
              onClick={() => {
                load(plan.commit().getState().rows);
                set(undefined);
              }}
            >
              Import records
            </button>
            <button
              onClick={() => {
                plan.cancel();
                set(undefined);
              }}
            >
              Cancel import
            </button>
          </>
        )}
      </div>
      {plan && (
        <p>
          {plan.count} rows ·{" "}
          {plan.ok
            ? JSON.stringify(plan.sample)
            : plan.rejected +
              " rejected · " +
              plan.errors
                .map((e) => "C" + (e.sourceRow! + 1) + " " + e.expected)
                .join(", ")}
        </p>
      )}
      {rows && <p data-testid="imported">Imported {JSON.stringify(rows)}</p>}
    </>
  );
}
function Validation() {
  const [rows, change] = useState<50000 | 100000>(50000);
  const [report, set] = useState<
    (
      | ReturnType<typeof schemaWorkload>
      | ReturnType<typeof sortWorkload>
      | ReturnType<typeof dirtyWorkload>
    ) & {
      environment: ReturnType<typeof browserEnvironment>;
    }
  >();
  const [error, show] = useState("");
  return (
    <>
      <h2>Schema benchmark</h2>
      <div className="controls">
        <label>
          Validation rows{" "}
          <select
            value={rows}
            onChange={(e) => {
              change(e.target.value === "50000" ? 50000 : 100000);
              set(undefined);
              show("");
            }}
          >
            <option value="50000">50,000</option>
            <option value="100000">100,000</option>
          </select>
        </label>
        {(
          [
            ["Run validation", schemaWorkload],
            ["Run sorting", sortWorkload],
            ["Run dirty tracking", dirtyWorkload],
          ] as const
        ).map(([label, run]) => (
          <button
            key={label}
            onClick={() => {
              show("");
              set(undefined);
              try {
                set({ ...run(rows), environment: browserEnvironment() });
              } catch (e) {
                show(String(e));
              }
            }}
          >
            {label}
          </button>
        ))}
        {report && (
          <button
            onClick={() => downloadJson(report, report.scenario + "-" + rows)}
          >
            {"perRowUs" in report
              ? "Download validation"
              : "remaining" in report
                ? "Download dirty tracking"
                : "Download sorting"}
          </button>
        )}
      </div>
      {error && <p>{error}</p>}
      {report && (
        <>
          <p>
            {"remaining" in report
              ? report.rows + " worksheet rows"
              : report.checked + " records checked"}{" "}
            ·{" "}
            {"perRowUs" in report
              ? report.perRowUs.toFixed(2) +
                " µs per row · first and last errors located · peak memory unavailable"
              : "remaining" in report
                ? "100 changed cells, 1 later edit preserved, undo to clean"
                : "ascending, descending and original order verified"}
          </p>
          <dl>
            {Object.entries(report.timings).map(([stage, time]) => (
              <div key={stage}>
                <dt>{stage}</dt>
                <dd>{time.toFixed(2)} ms</dd>
              </div>
            ))}
          </dl>
        </>
      )}
    </>
  );
}
export function Conversion() {
  return (
    <>
      <Migration />
      <Import />
      <Validation />
    </>
  );
}
