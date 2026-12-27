import { Check, Pencil } from "lucide-react";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  reviewConditionalFormatting,
  type ConditionalReview,
  type ReviewedCondition,
  type WorkbookPresenter,
} from "@dattum/core";
import { WorksheetPane } from "./WorksheetPane";
import "./worksheet-conditions.css";

const fills = [
  ["Green", "#CDF1DC"],
  ["Yellow", "#FFF2A8"],
  ["Rose", "#FFD6D9"],
  ["Blue", "#D6E6FF"],
] as const;
type Session = {
  review: ConditionalReview;
  sheetId: string;
  revision: number;
  id: number;
};
const message = (error: unknown) =>
  error instanceof Error ? error.message : "Select the range again.";

/** Bind each draft to the current physical selection. Keep the pane mounted across edits
 * so changing the threshold from the grid leaves keyboard focus in the grid. */
export function ConditionsPane({
  presenter,
  close,
  reveal,
}: {
  presenter: WorkbookPresenter;
  close: () => void;
  reveal: () => void;
}) {
  const [session, set] = useState<Session | string>();
  const focusNext = useRef(true);
  const serial = useRef(0);
  const view = useSyncExternalStore(presenter.subscribe, presenter.getSnapshot);
  // Release the prior session after navigation. Synchronous disposal inside a
  // selection observer would cancel a jump before it can restore grid focus.
  useLayoutEffect(() => {
    if (view.mode !== "navigate") {
      set("Finish editing or reviewing the paste to change a rule.");
      return;
    }
    try {
      const review = reviewConditionalFormatting(presenter);
      set({
        review,
        sheetId: view.sheetId,
        revision: view.revision,
        id: ++serial.current,
      });
      return review.dispose;
    } catch (error) {
      set(message(error));
    }
  }, [presenter, view]);
  return (
    <WorksheetPane title="Conditional formatting" close={close}>
      {typeof session === "string" ? (
        <p>{session}</p>
      ) : (
        session && (
          <RuleEditor
            key={session.id}
            session={session}
            reveal={reveal}
            focusNext={focusNext}
          />
        )
      )}
    </WorksheetPane>
  );
}

function RuleEditor({
  session: { review, sheetId, revision },
  reveal,
  focusNext,
}: {
  session: Session;
  reveal: () => void;
  focusNext: { current: boolean };
}) {
  const field = useRef<HTMLInputElement>(null);
  const [loadId, loaded] = useState(0);
  const [entry, edit] = useState<ReviewedCondition>();
  const initial = review.anchor + ">=3";
  const [expression, write] = useState(initial);
  const [fill, paint] = useState<string | undefined>(fills[0][1]);
  const [stop, stopping] = useState(false);
  const [error, warn] = useState("");
  const target = entry?.range ?? review.range;
  function focus() {
    field.current?.focus();
    field.current?.select();
  }
  useLayoutEffect(() => {
    // Select only after React sets the new controlled value. Selecting
    // earlier places the caret at the end of a different expression.
    if (focusNext.current || loadId) {
      focusNext.current = false;
      focus();
    }
  }, [focusNext, loadId]);
  function load(item?: ReviewedCondition) {
    edit(item);
    write(item?.rule.expression ?? initial);
    paint(item ? item.rule.appearance.fill : fills[0][1]);
    stopping(!!item?.rule.stop);
    warn("");
    loaded((id) => id + 1);
  }
  let preview: ReturnType<ConditionalReview["preview"]> | undefined;
  let issue = "";
  try {
    preview = review.preview({ expression, fill, stop }, entry);
  } catch (e) {
    issue = message(e);
  }
  function commit(apply: () => number) {
    try {
      const next = apply();
      // Real edits replace this form after the presenter refreshes.
      if (next === revision) load();
      else focusNext.current = true;
    } catch (error) {
      warn(message(error));
    }
  }
  return (
    <div className="worksheet-conditions">
      <form
        onSubmit={(event) => {
          event.preventDefault();
          if (preview) commit(preview.apply);
        }}
      >
        <div className="condition-range">
          <strong>
            {entry ? "Edit rule " + (entry.index + 1) : "New rule"}
          </strong>
          <span>{target}</span>
        </div>
        <label>
          Comparison
          <input
            ref={field}
            type="text"
            spellCheck={false}
            autoComplete="off"
            value={expression}
            aria-invalid={!!issue}
            onChange={(event) => {
              write(event.target.value);
              warn("");
            }}
          />
        </label>
        <p className="condition-hint">
          Use a cell and a value, like C2&gt;=3. Lock a threshold with $ signs,
          like C2&gt;=$I$2.
        </p>
        <div className="condition-palette" role="group" aria-label="Rule fill">
          {fills.map(([name, color]) => (
            <button
              type="button"
              key={color}
              title={name + " fill"}
              aria-label={name + " fill"}
              aria-pressed={fill?.toUpperCase() === color}
              style={{ backgroundColor: color }}
              onClick={() => {
                paint(color);
                warn("");
              }}
            >
              {fill?.toUpperCase() === color && (
                <Check size={18} aria-hidden="true" />
              )}
            </button>
          ))}
        </div>
        <label className="condition-stop">
          <input
            type="checkbox"
            checked={stop}
            onChange={(e) => {
              stopping(e.target.checked);
              warn("");
            }}
          />
          Stop after a match
        </label>
        {preview && (
          <p role="status" className="condition-preview">
            {preview.appearance?.fill && (
              <i
                aria-hidden="true"
                style={{ backgroundColor: preview.appearance.fill }}
              />
            )}
            {preview.anchor +
              {
                match: " matches.",
                miss: " does not match.",
                blocked: " is blocked by an earlier rule.",
                skipped: " skipped. The comparison uses a formula or error.",
              }[preview.outcome]}
          </p>
        )}
        {(issue || error) && <p role="alert">{issue || error}</p>}
        <div className="pane-actions">
          {entry && (
            <button type="button" onClick={() => load()}>
              Cancel
            </button>
          )}
          <button className="pane-primary" disabled={!preview} type="submit">
            {entry ? "Update rule" : "Add rule"}
          </button>
        </div>
        {entry && (
          <button
            className="remove-condition"
            type="button"
            onClick={() => commit(() => review.remove(entry))}
          >
            Remove rule
          </button>
        )}
      </form>
      <div className="condition-list">
        <strong>
          Workbook rules · {review.rules.length + review.hiddenRules} of 32
        </strong>
        {review.hiddenRules > 0 && (
          <p>
            {review.hiddenRules}{" "}
            {review.hiddenRules === 1
              ? "rule on a hidden worksheet"
              : "rules on hidden worksheets"}{" "}
            included in this total.
          </p>
        )}
        {review.rules.map((item) => (
          <div key={item.index} className="condition-item">
            <button
              type="button"
              aria-label={"Go to " + item.sheetName + " " + item.range}
              aria-description={
                "Rule " + (item.index + 1) + ". " + item.rule.expression
              }
              onClick={() => {
                try {
                  if (review.goTo(item)) reveal();
                  else warn("Selection changed. Choose the rule again.");
                } catch (e) {
                  warn(message(e));
                }
              }}
            >
              <i
                aria-hidden="true"
                style={{ backgroundColor: item.rule.appearance.fill }}
              />
              <span>
                {item.index + 1}. {item.sheetName} · {item.range}
              </span>
              <code>{item.rule.expression}</code>
              {item.relation === "overlap" && <small>Overlaps selection</small>}
            </button>
            {item.rule.sheetId === sheetId && (
              <button
                aria-label={"Edit rule " + (item.index + 1)}
                title="Edit rule"
                onClick={() => load(item)}
              >
                <Pencil size={16} aria-hidden="true" />
              </button>
            )}
          </div>
        ))}
        {review.rules.length > 0 && (
          <p>
            Earlier rules take priority. Remove all rules before downloading
            XLSX, and all rules on a sheet before inserting or deleting rows or
            columns.
          </p>
        )}
        <p>
          Rules compare stored values. Formula and error inputs are skipped.
          Blank cells compare as zero, empty text or false.
        </p>
      </div>
    </div>
  );
}
