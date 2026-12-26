import { columnLabels } from "./column-labels";
import {
  createWorksheetTables,
  parseAddress,
  type WorkbookPresenter,
  type WorksheetTables,
} from "@dattam/core";
import {
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { WorksheetPane } from "./WorksheetPane";
import { suggestedRange } from "./WorksheetList";
import "./worksheet-data.css";

type State = ReturnType<WorkbookPresenter["getSnapshot"]>;
type Props = {
  presenter: WorkbookPresenter;
  sample: boolean;
  create: boolean;
  close: () => void;
  reveal: () => void;
};
type Active = Props & { tools: WorksheetTables; state: State };
type Review = ReturnType<WorksheetTables["review"]>;
const message = (error: unknown) =>
  error instanceof Error ? error.message : "Unable to update the table.";

/** Bind the pane only to the live authored presenter and share its calculation. */
export function TablePane(props: Props) {
  const { presenter } = props;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  const [tools, setTools] = useState<WorksheetTables>();
  useLayoutEffect(() => {
    const controller = createWorksheetTables(presenter);
    setTools(controller);
    return controller.dispose;
  }, [presenter]);
  return tools ? (
    <SheetTables key={state.sheetId} {...props} tools={tools} state={state} />
  ) : null;
}
function SheetTables(props: Active) {
  const { state, close } = props;
  const [creating, create] = useState(props.create);
  const [chosen, choose] = useState("");
  const tables =
    state.book.tables?.filter((t) => t.sheetId === state.sheetId) ?? [];
  const table = tables.find((t) => t.name === chosen) ?? tables[0];
  return (
    <WorksheetPane close={close} title={creating ? "Create table" : "Tables"}>
      {creating ? (
        <TableForm
          {...props}
          created={(name) => {
            choose(name);
            create(false);
          }}
        />
      ) : !table ? (
        <>
          <p>No tables on this sheet.</p>
          <button type="button" onClick={() => create(true)}>
            Create table
          </button>
        </>
      ) : (
        <div className="worksheet-data">
          <label>
            Table
            <select
              aria-label="Table"
              value={table.name}
              onChange={(event) => choose(event.target.value)}
            >
              {tables.map((t) => (
                <option key={t.name}>{t.name}</option>
              ))}
            </select>
          </label>
          <ManageTable {...props} key={table.name} name={table.name} />
        </div>
      )}
    </WorksheetPane>
  );
}

function TableForm({
  tools,
  state,
  sample,
  created,
}: Active & { created: (name: string) => void }) {
  const [custom, setRange] = useState<string>();
  const [calculate, toggle] = useState<boolean>();
  const [factors, setFactors] = useState<string[]>([]);
  const [plan, review] = useState<{ before: State; value: Review }>();
  const [error, setError] = useState("");
  const sales = sample && state.sheetId === "sales";
  const [name, rename] = useState(
    sales ? "SalesData" : sample ? "InventoryData" : "Table1",
  );
  const suggestion = suggestedRange(state, false);
  const range =
    custom ??
    (suggestion ||
      (sample && !state.wholeColumns && !state.wholeRows
        ? sales
          ? "A1:E9"
          : "A1:C5"
        : ""));
  const normalized = range.trim().toUpperCase();
  const product = calculate ?? (sales && normalized === "A1:E9");
  const busy = state.mode !== "navigate";
  let labels: readonly string[] = [];
  if (!busy && product) {
    try {
      labels = tools.headers(normalized);
    } catch {
      /* Review shows the exact error. */
    }
  }
  const sources = labels.slice(0, -1);
  const title = columnLabels(
    plan && !product ? plan.value.labels : labels,
    plan && !product ? plan.value.range : normalized,
  );
  const factor = (index: number) =>
    sources.includes(factors[index])
      ? factors[index]
      : (sources.at(index - 2) ?? sources[0] ?? "");
  function reset() {
    review(undefined);
    setError("");
  }
  const stale = plan && plan.before !== state;
  return (
    <form
      className="worksheet-data"
      onSubmit={(event) => {
        event.preventDefault();
        try {
          setError("");
          if (plan && !stale) {
            plan.value.create();
            created(plan.value.name);
          } else {
            const value = tools.review({
              range: normalized,
              name,
              ...(product
                ? { product: { left: factor(0), right: factor(1) } }
                : {}),
            });
            review({ before: state, value });
          }
        } catch (error) {
          setError(message(error));
        }
      }}
    >
      <label>
        Table name
        <input
          type="text"
          value={name}
          onChange={(e) => {
            reset();
            rename(e.target.value);
          }}
        />
      </label>
      <label>
        Table range
        <input
          type="text"
          placeholder="A1:D5"
          value={range}
          onChange={(e) => {
            reset();
            setRange(e.target.value);
            setFactors([]);
          }}
        />
      </label>
      <p>
        Include one header row. Only the columns in this range expand when you
        add a record.
      </p>
      <label className="list-check">
        <input
          type="checkbox"
          checked={product}
          onChange={(e) => {
            reset();
            toggle(e.target.checked);
          }}
        />
        Calculate last column
      </label>
      {product && (
        <>
          {labels.length > 0 && (
            <strong>
              {title(labels.at(-1)!)} = {title(factor(0))} × {title(factor(1))}
            </strong>
          )}
          <div className="product-factors">
            {["Left factor", "Right factor"].map((label, i) => (
              <label key={label}>
                {label}
                <select
                  value={factor(i)}
                  onChange={(e) => {
                    const next = [factor(0), factor(1)];
                    next[i] = e.target.value;
                    reset();
                    setFactors(next);
                  }}
                >
                  {sources.map((s) => (
                    <option key={s} value={s}>
                      {title(s)}
                    </option>
                  ))}
                </select>
              </label>
            ))}
          </div>
        </>
      )}
      {busy ? (
        <p>Finish the worksheet edit or paste first.</p>
      ) : stale ? (
        <p role="status">The sheet changed. Review the range again.</p>
      ) : (
        plan && (
          <div className="table-review" role="status">
            <strong>
              {plan.value.sheet} · {plan.value.range}
            </strong>
            <p>
              {plan.value.records} records · {plan.value.fill} new formulas
            </p>
            <dl>
              {plan.value.fields.map((f) => (
                <div key={f.name}>
                  <dt>{title(f.name)}</dt>
                  <dd>{f.type}</dd>
                </div>
              ))}
            </dl>
          </div>
        )
      )}
      {error && <p role="alert">{error}</p>}
      <div className="pane-actions">
        <button type="submit" className="pane-primary" disabled={busy}>
          {plan && !stale ? "Create table" : "Review table"}
        </button>
      </div>
    </form>
  );
}

function ManageTable({
  name,
  tools,
  state,
  presenter,
  reveal,
}: Active & { name: string }) {
  const [draft, setDraft] = useState<{
    before: State;
    values: string[];
    signature: string;
  }>();
  const first = useRef<HTMLInputElement>(null);
  const returning = useRef(false);
  useLayoutEffect(() => {
    if (returning.current) {
      returning.current = false;
      first.current?.focus();
    }
  }, [draft]);
  const [error, setError] = useState("");
  const [saved, setSaved] = useState<{ text: string; revision: number }>();
  const table = useMemo(
    () => (state.mode === "navigate" ? tools.inspect(name) : undefined),
    [state, name, tools],
  );
  if (!table) return <p>Finish the worksheet edit or paste to continue.</p>;
  const fields = table.fields.filter((f) => f.type !== "product");
  const signature = JSON.stringify(fields);
  const title = columnLabels(table.labels, table.range);
  const stale = draft && draft.before !== state;
  const original = draft?.before.book.tables?.find((t) => t.name === name);
  const current = state.book.tables?.find((t) => t.name === name);
  const same = original === current && draft?.signature === signature;
  return (
    <>
      <div className="table-summary">
        <div>
          <strong>{table.range}</strong>
          <br />
          {table.records} records
        </div>
        <button
          type="button"
          onClick={() => {
            try {
              table.select();
              reveal();
            } catch (error) {
              setError(message(error));
            }
          }}
        >
          Select table
        </button>
      </div>
      {table.product && (
        <p>
          {title(table.product.field)} = {title(table.product.left)} ×{" "}
          {title(table.product.right)}
        </p>
      )}
      {saved?.revision === state.revision && <p role="status">{saved.text}</p>}
      {table.blocked ? (
        <p role="status">{table.blocked}</p>
      ) : (
        <form
          className="worksheet-data"
          onSubmit={(event) => {
            event.preventDefault();
            if (stale) return;
            try {
              const revision = table.append(
                draft?.values ?? fields.map(() => ""),
              );
              setDraft(undefined);
              setError("");
              setSaved({ text: "Added " + table.target, revision });
              // Only reveal the new record if the host left us on this sheet.
              const next = presenter.getSnapshot();
              if (
                next.revision === revision &&
                next.mode === "navigate" &&
                next.sheetId === state.sheetId &&
                table.target
              ) {
                presenter.select(parseAddress(table.target.split(":")[1]));
                reveal();
              }
            } catch (error) {
              setError(message(error));
            }
          }}
        >
          <strong>New record · {table.target}</strong>
          {fields.map((field, i) => (
            <label key={field.name}>
              {title(field.name)}
              <input
                ref={i === 0 ? first : undefined}
                type="text"
                placeholder={
                  field.type === "boolean"
                    ? "true or false"
                    : field.type === "number"
                      ? "Number"
                      : "Text"
                }
                value={draft?.values[i] ?? ""}
                disabled={!!stale}
                onChange={(e) => {
                  const values = draft?.values.slice() ?? fields.map(() => "");
                  values[i] = e.target.value;
                  setDraft({ before: state, values, signature });
                  setError("");
                  setSaved(undefined);
                }}
              />
            </label>
          ))}
          {stale && (
            <>
              <p role="status">
                The sheet changed. Check the target before appending.
              </p>
              <div className="pane-actions">
                <button
                  type="button"
                  onClick={() => {
                    returning.current = true;
                    setDraft(undefined);
                    setError("");
                  }}
                >
                  Discard input
                </button>
                {same && (
                  <button
                    type="button"
                    onClick={() => {
                      returning.current = true;
                      setDraft({
                        before: state,
                        values: draft.values,
                        signature,
                      });
                    }}
                  >
                    Keep input
                  </button>
                )}
              </div>
            </>
          )}
          <div className="pane-actions">
            <button className="pane-primary" disabled={!!stale} type="submit">
              Append record
            </button>
          </div>
        </form>
      )}
      {error && <p role="alert">{error}</p>}
    </>
  );
}
