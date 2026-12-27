import type { Calculation } from "./calculation.js";
import type { FormulaEntry, WorkbookEntry } from "./authored.js";
import type { MenuContext } from "./menus.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

type State = MenuContext["snapshot"];
type Session = {
  entry: WorkbookEntry;
  calculation?: Calculation;
  current: () => State;
  closed: () => boolean;
  visit: () => number;
  intent: () => number;
  toggle: () => void;
  protect: <T>(fn: () => T) => T | undefined;
};
// Key by the actual presenter. A snapshot or a copy of the object is never
// sufficient authority, even for another view of the same workbook.
const sessions = new WeakMap<object, Session>();
export function bindEntrySession(view: object, session: Session) {
  sessions.set(view, session);
}
export function entrySession(presenter: WorkbookPresenter, snapshot: State) {
  const session = sessions.get(presenter);
  if (!session) throw Error("Worksheet editing unavailable");
  if (
    session.current() !== snapshot ||
    session.entry.editor.getWorkbook() !== snapshot.book
  )
    throw Error("Selection changed");
  if (snapshot.mode !== "navigate")
    throw Error("Finish the current edit or paste first.");
  return session;
}

export function formulaSession(presenter: WorkbookPresenter, snapshot: State) {
  if (!sessions.has(presenter) || !snapshot.canEditFormulas)
    throw Error("Formula editing unavailable");
  // Only a formula grant can set canEditFormulas on the exact current snapshot.
  return entrySession(presenter, snapshot) as Session & {
    entry: FormulaEntry;
    calculation: Calculation;
  };
}

// A previously installed validator can close the presenter or its tool. Recheck
// before publication, while allowing listeners to navigate after the write.
export function commitWorksheet(
  p: WorkbookPresenter,
  session: Session,
  before: State,
  write: () => number,
  closed?: () => boolean,
) {
  const stop = session.entry.editor.registerValidator((_, book) => {
    if (
      book === before.book &&
      (closed?.() || session.closed() || p.getSnapshot() !== before)
    )
      throw Error("Worksheet changed. Review the range again.");
    return [];
  });
  try {
    let revision: number | undefined;
    session.protect(() => {
      revision = write();
    });
    return revision!;
  } finally {
    stop();
  }
}
