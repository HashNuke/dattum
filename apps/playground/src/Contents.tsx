import { sheetMenus } from "./sheet-menus";
import { useLayoutEffect, useState, type MouseEvent } from "react";
import {
  createWorkbookPresenter,
  type WorkbookPresenter,
  type WorkbookEditor,
} from "@dattam/core";
import { WorksheetGrid } from "@dattam/react";
import {
  currentExample,
  examplesByRoute,
  routes,
  type Example,
} from "./routes";
import "./contents.css";

export function useExample() {
  const [mode, set] = useState(currentExample);
  useLayoutEffect(() => {
    function sync() {
      set(currentExample());
    }
    window.addEventListener("popstate", sync);
    return () => window.removeEventListener("popstate", sync);
  }, []);
  useLayoutEffect(() => {
    document.title =
      (mode ? examplesByRoute[mode][1] : "Playgrounds") + " · Dattam";
    document.querySelector<HTMLElement>("main")?.focus({ preventScroll: true });
    window.scrollTo(0, 0);
  }, [mode]);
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
  history.pushState(null, "", e.currentTarget.href);
  window.dispatchEvent(new PopStateEvent("popstate"));
}
function entry(key: Example) {
  const [path, name, description] = examplesByRoute[key];
  return (
    <a key={key} href={path} aria-label={name} onClick={visit}>
      <div>
        <strong>{name}</strong>
        <p>{description}</p>
      </div>
      <svg
        aria-hidden="true"
        width="22"
        height="22"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.7"
      >
        <path d="M4 12h16m-7-7 7 7-7 7" />
      </svg>
    </a>
  );
}
export function Contents() {
  return (
    <div className="contents">
      <h1>Playgrounds</h1>
      {entry("blank")}
      <div className="catalog">
        {["Spreadsheet demos", "Developer demos"].map((title, i) => (
          <div key={title}>
            <h2>{title}</h2>
            {(i ? routes.slice(6) : routes.slice(1, 6)).map(entry)}
          </div>
        ))}
      </div>
    </div>
  );
}
export function Blank({ editor }: { editor: WorkbookEditor }) {
  const [view, set] = useState<{
    presenter: WorkbookPresenter;
    menus: ReturnType<typeof sheetMenus>;
  }>();
  useLayoutEffect(() => {
    const presenter = createWorkbookPresenter(editor);
    const task = new AbortController();
    set({ presenter, menus: sheetMenus(editor, task.signal) });
    return () => {
      task.abort();
      presenter.dispose();
    };
  }, [editor]);
  return (
    <div className="blank-sheet">
      {view && <WorksheetGrid {...view} rows={80} columns={26} />}
      <footer>
        <span>Type to replace · Double-click or F2 to edit</span>
        <span>Changes stay in this tab until reload</span>
      </footer>
    </div>
  );
}
