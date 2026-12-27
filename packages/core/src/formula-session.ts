import { formulaInput } from "./formula-input.js";
import { tableAt } from "./tables.js";
import type { Workbook } from "./workbook.js";
import type { Cell } from "./index.js";
import type { Calculation } from "./calculation.js";
import type { FormulaEntry, WorkbookEntry } from "./authored.js";
import type { MenuContext } from "./menus.js";
import type {
  WorkbookPresenter,
  WorkbookPresenterOptions,
} from "./workbook-presenter.js";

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
// Keep trusted entry and private command wiring on the authored side of the
// capability. A literal-only presenter never needs these implementations.
export function prepareEntrySession(
  entry: WorkbookEntry,
  formulas: { entry: FormulaEntry; calculate: () => Calculation } | undefined,
  options: WorkbookPresenterOptions,
  readDraft: Parameters<typeof formulaInput>[0],
  replaceDraft: Parameters<typeof formulaInput>[1],
) {
  if (formulas && options.calculate !== undefined)
    throw Error("Formula entry owns its calculation");
  const calculation =
    formulas?.calculate() ?? options.calculate?.(entry.editor);
  return {
    calculation,
    createFormulaInput:
      formulas && (() => formulaInput(readDraft, replaceDraft)),
    canEditFormula(book: Workbook, sheetId: string, selection: Cell) {
      return !!formulas && !tableAt(book, sheetId, selection);
    },
    commit(
      at: Cell & { sheetId: string },
      { base, text, formula }: { base: number; text: string; formula: boolean },
    ) {
      return formula
        ? formulas!.entry.applyFormula(base, at, text.slice(1))
        : entry.apply(base, at, text);
    },
    bind(
      view: object,
      session: Pick<
        Session,
        "current" | "closed" | "intent" | "visit" | "toggle"
      >,
      submit: (busy: boolean) => void,
    ) {
      sessions.set(view, {
        ...session,
        entry,
        calculation,
        protect(fn) {
          submit(true);
          try {
            const result = fn();
            return session.closed() ? undefined : result;
          } finally {
            submit(false);
          }
        },
      });
    },
  };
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
