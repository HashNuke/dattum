import type { Calculation } from "./calculation.js";
import type { FormulaEntry } from "./authored.js";
import type { MenuContext } from "./menus.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

type Session = {
  entry: FormulaEntry;
  calculation: Calculation;
  current: () => MenuContext["snapshot"];
  closed: () => boolean;
  visit: () => number;
  toggle: () => void;
  protect: <T>(fn: () => T) => T | undefined;
};
// Key by the actual presenter. A snapshot or a copy of the object is never
// sufficient authority, even for another view of the same workbook.
const sessions = new WeakMap<object, Session>();
export function bindFormulaSession(view: object, session: Session) {
  sessions.set(view, session);
}
export function formulaSession(
  presenter: WorkbookPresenter,
  snapshot: MenuContext["snapshot"],
) {
  const session = sessions.get(presenter);
  if (!session) throw Error("Formula editing unavailable");
  if (
    session.current() !== snapshot ||
    snapshot.mode !== "navigate" ||
    session.entry.editor.getWorkbook() !== snapshot.book
  )
    throw Error("Selection changed");
  return session;
}
