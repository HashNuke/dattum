import { ArrowRight } from "lucide-react";
import { useLayoutEffect, useState, type MouseEvent } from "react";
import {
  currentExample,
  examplesByRoute,
  routes,
  type Example,
  type Task,
} from "./routes";
import "./contents.css";

function currentPage() {
  return { mode: currentExample(), hash: location.hash };
}

export function useExample() {
  const [{ mode, hash }, set] = useState(currentPage);
  useLayoutEffect(() => {
    function sync() {
      set(currentPage());
    }
    window.addEventListener("popstate", sync);
    window.addEventListener("hashchange", sync);
    return () => {
      window.removeEventListener("popstate", sync);
      window.removeEventListener("hashchange", sync);
    };
  }, []);
  useLayoutEffect(() => {
    document.title =
      (mode ? examplesByRoute[mode].title : "Playgrounds") + " · Dattam";
    const main = document.querySelector<HTMLElement>("main");
    const target =
      !mode && hash === "#developer-demos"
        ? document.getElementById("developer-demos")
        : null;
    if (target) {
      target.focus({ preventScroll: true });
      target.scrollIntoView({ block: "start" });
      // Back and Forward can restore the old scroll after this effect.
      // Keep focus visible without following a user who has moved on.
      const next = requestAnimationFrame(() => {
        if (document.activeElement === target)
          target.scrollIntoView({ block: "start" });
      });
      return () => cancelAnimationFrame(next);
    }
    // A resumed in-place session may already have restored a live draft.
    if (mode !== "workspace" || !main?.contains(document.activeElement))
      main?.focus({ preventScroll: true });
    window.scrollTo(0, 0);
  }, [mode, hash]);
  return mode;
}
export function visit(e: MouseEvent<HTMLAnchorElement>) {
  if (
    e.ctrlKey ||
    e.metaKey ||
    e.shiftKey ||
    e.altKey ||
    e.button !== 0 ||
    e.defaultPrevented
  )
    return;
  e.preventDefault();
  navigate(e.currentTarget.href);
}
/** Use the same in-tab history for anchors and spreadsheet menu commands. */
export function navigate(path: string) {
  history.pushState(null, "", path);
  window.dispatchEvent(new PopStateEvent("popstate"));
}
function entry(key: Example) {
  const { path, title: name, summary: description } = examplesByRoute[key];
  return (
    <a key={key} href={path} aria-label={name} onClick={visit}>
      <div>
        <strong>{name}</strong>
        <p>{description}</p>
      </div>
      <ArrowRight aria-hidden="true" size={22} strokeWidth={1.7} />
    </a>
  );
}
export function Contents() {
  return (
    <div className="contents">
      <h1>Playgrounds</h1>
      {entry("workspace")}
      <p className="catalog-note">
        These examples use separate sample data. Return to Spreadsheet in this
        tab to resume your work.
      </p>
      <div className="catalog">
        {(["task", "developer"] as const).map((audience) => (
          <div key={audience}>
            {audience === "task" ? (
              <h2>Spreadsheet tasks</h2>
            ) : (
              <h2 id="developer-demos" tabIndex={-1}>
                Developer demos
              </h2>
            )}
            {routes
              .filter(
                (key) =>
                  key !== "workspace" &&
                  examplesByRoute[key].audience === audience,
              )
              .map(entry)}
          </div>
        ))}
      </div>
    </div>
  );
}
/** Keep instructions in document flow so they never cover the selection. */
export function TaskSteps({
  example,
}: {
  example: Pick<Task, "steps" | "expected">;
}) {
  const [open, toggle] = useState(false);
  return (
    <>
      <button
        className="steps-toggle"
        aria-expanded={open}
        aria-controls="task-steps"
        onClick={() => toggle(!open)}
      >
        {open ? "Hide steps" : "Show steps"}
      </button>
      <StepList example={example} hidden={!open} />
    </>
  );
}

export function StepList({
  example,
  hidden = false,
}: {
  example: Pick<Task, "steps" | "expected">;
  hidden?: boolean;
}) {
  return (
    <div id="task-steps" hidden={hidden}>
      <ol>
        {example.steps.map((step) => (
          <li key={step}>{step}</li>
        ))}
      </ol>
      <p>{example.expected}</p>
    </div>
  );
}
