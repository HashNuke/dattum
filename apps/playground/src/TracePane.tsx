import { useLayoutEffect, useRef, useState } from "react";
import {
  address,
  createFormulaTrace,
  type FormulaTrace,
  type FormulaTracePage,
  type FormulaTraceReview,
  type TraceDirection,
  type TraceMatch,
  type WorkbookPresenter,
} from "@dattum/core";
import { WorksheetPane } from "./WorksheetPane";

type Result = {
  trace: FormulaTrace;
  page: FormulaTracePage;
  id: number;
  paged?: boolean;
};
const message = (error: unknown) =>
  error instanceof Error ? error.message : "Unable to trace this selection.";

/** Own one inspector while the pane is open. An edit or a change of sheet
 * invalidates both the occurrence checkboxes and any pending review. */
export function TracePane({
  presenter,
  initial,
  close,
  reveal,
}: {
  presenter: WorkbookPresenter;
  initial: TraceDirection;
  close: () => void;
  reveal: () => void;
}) {
  const [direction, setDirection] = useState(initial);
  const [downstream, setDownstream] = useState(false);
  const [result, setResult] = useState<Result | string>();
  const sequence = useRef(0);
  useLayoutEffect(() => {
    let trace: FormulaTrace | undefined;
    function refresh() {
      if (presenter.getSnapshot().mode !== "navigate") {
        setResult("Finish editing or reviewing the paste to continue tracing.");
        return;
      }
      try {
        trace ??= createFormulaTrace(presenter, { limit: 25 });
        const page = trace.read(
          direction,
          direction === "dependents" && downstream,
        );
        setResult({ trace, page, id: ++sequence.current });
      } catch (error) {
        setResult(message(error));
      }
    }
    refresh();
    const stop = presenter.subscribe(refresh);
    return () => {
      stop();
      trace?.dispose();
    };
  }, [presenter, direction, downstream]);
  return (
    <WorksheetPane title="Formula trace" close={close}>
      <div
        className="trace-direction"
        role="group"
        aria-label="Trace direction"
      >
        <button
          type="button"
          aria-pressed={direction === "precedents"}
          onClick={() => setDirection("precedents")}
        >
          Precedents
        </button>
        <button
          type="button"
          aria-pressed={direction === "dependents"}
          onClick={() => setDirection("dependents")}
        >
          Dependents
        </button>
      </div>
      {direction === "dependents" && (
        <label className="trace-further">
          <input
            type="checkbox"
            checked={downstream}
            onChange={(e) => setDownstream(e.target.checked)}
          />
          Include downstream formulas
        </label>
      )}
      {typeof result === "string" ? (
        <p role="status">{result}</p>
      ) : (
        result && (
          <TraceResults
            key={result.id}
            {...result}
            reveal={reveal}
            next={(page) =>
              setResult({
                trace: result.trace,
                page,
                id: ++sequence.current,
                paged: true,
              })
            }
          />
        )
      )}
    </WorksheetPane>
  );
}

function TraceResults({
  trace,
  page,
  next,
  paged,
  reveal,
}: Result & { next: (page: FormulaTracePage) => void; reveal: () => void }) {
  const [choices, setChoices] = useState<TraceMatch[]>([]);
  const [target, setTarget] = useState("");
  const [review, setReview] = useState<FormulaTraceReview>();
  const [error, setError] = useState("");
  const dependents = page.direction === "dependents";
  const selectable = page.matches.some((m) => m.editable);
  const action = (run: () => void) => {
    setError("");
    try {
      run();
    } catch (e) {
      setError(message(e));
    }
  };
  const confirm = useRef<HTMLButtonElement>(null);
  const input = useRef<HTMLInputElement>(null);
  const items = useRef<HTMLUListElement>(null);
  const pager = useRef<HTMLButtonElement>(null);
  const omitted = useRef<HTMLParagraphElement>(null);
  const alert = useRef<HTMLParagraphElement>(null);
  useLayoutEffect(() => {
    if (!paged) return;
    if (!items.current) {
      // A page may have used its entire allowance on hidden worksheets.
      (pager.current ?? omitted.current)?.focus();
      return;
    }
    const container = items.current.closest(".pane-content");
    if (container) container.scrollTop = 0;
    // Let the browser reveal the focused match below a tall omission notice.
    items.current.querySelector("button")?.focus();
  }, [paged]);
  useLayoutEffect(() => {
    if (review) confirm.current?.focus();
    else input.current?.focus();
  }, [review]);
  useLayoutEffect(() => {
    if (error) alert.current?.scrollIntoView({ block: "nearest" });
  }, [error]);
  return (
    <>
      <p className="trace-origin" role="status">
        {dependents ? "Formulas that use " : "References in "}
        <strong>{page.label}</strong>
      </p>
      {page.message && <p>{page.message}</p>}
      {page.hiddenMatches !== undefined && (
        <p ref={omitted} tabIndex={-1} role="status">
          {(page.more || page.incomplete) && "At least "}
          {page.hiddenMatches}{" "}
          {page.hiddenMatches === 1
            ? "match on a hidden worksheet is omitted."
            : "matches on hidden worksheets are omitted."}
          {dependents && " Replacement is unavailable."}
        </p>
      )}
      {page.incomplete && (
        <p>
          Some references are unresolved or unavailable. Results may be
          incomplete.
        </p>
      )}
      {page.cycle && <p>A circular reference was found.</p>}
      {error && !choices.length && (
        <p ref={alert} role="alert">
          {error}
        </p>
      )}
      {review ? (
        <div className="trace-review">
          {review.formulas.map((diff) => (
            <div key={address(diff.from)}>
              <strong>{address(diff.from)}</strong>
              <small>Before</small>
              <code>={diff.before}</code>
              <small>After</small>
              <code>={diff.after}</code>
            </div>
          ))}
          {review.excluded > 0 && (
            <p>
              {review.excluded} other static{" "}
              {review.excluded === 1 ? "reference stays" : "references stay"}{" "}
              unchanged.
            </p>
          )}
          <div className="pane-actions">
            <button
              type="button"
              onClick={() => {
                review.cancel();
                setReview(undefined);
              }}
            >
              Cancel
            </button>
            <button
              className="pane-primary"
              ref={confirm}
              type="button"
              onClick={() =>
                action(() => {
                  setReview(undefined);
                  review.apply();
                  reveal();
                })
              }
            >
              Apply changes
            </button>
          </div>
        </div>
      ) : (
        <>
          {!!page.matches.length && (
            <ul ref={items} className="trace-matches">
              {page.matches.map((m) => (
                <li key={m.id}>
                  <div>
                    <button
                      type="button"
                      onClick={() =>
                        action(() => {
                          trace.jump(page, m);
                          reveal();
                        })
                      }
                    >
                      {m.label}
                    </button>
                    {m.via.length > 0 ? (
                      <small>via {m.via.join(" → ")}</small>
                    ) : m.kind === "runtime" ? (
                      <small>Observed at runtime</small>
                    ) : (
                      <small>
                        {m.token} · character {m.start! + 2}
                      </small>
                    )}
                  </div>
                  {m.editable && (
                    <input
                      type="checkbox"
                      checked={choices.includes(m)}
                      aria-label={
                        "Replace " +
                        m.token +
                        " in " +
                        m.label +
                        " at character " +
                        (m.start! + 2)
                      }
                      onChange={(e) =>
                        setChoices(
                          e.target.checked
                            ? [...choices, m]
                            : choices.filter((value) => value !== m),
                        )
                      }
                    />
                  )}
                </li>
              ))}
            </ul>
          )}
          {(page.more || paged) && (
            <button
              type="button"
              ref={pager}
              disabled={choices.length > 0}
              onClick={() =>
                action(() =>
                  next(page.more ? trace.next(page) : trace.first(page)),
                )
              }
            >
              {page.more ? "Next matches" : "First matches"}
            </button>
          )}
          {selectable && !choices.length && (
            <p>Check a direct reference to change its target.</p>
          )}
          {choices.length > 0 && (
            <form
              className="trace-edit"
              onSubmit={(e) => {
                e.preventDefault();
                action(() => setReview(trace.preview!(page, choices, target)));
              }}
            >
              {error && (
                <p ref={alert} role="alert">
                  {error}
                </p>
              )}
              <label>
                New reference
                <input
                  ref={input}
                  type="text"
                  placeholder="B2"
                  value={target}
                  onChange={(e) => {
                    setTarget(e.target.value);
                    setError("");
                  }}
                />
              </label>
              <button className="pane-primary" type="submit">
                Review changes
              </button>
            </form>
          )}
        </>
      )}
    </>
  );
}
