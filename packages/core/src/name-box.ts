import { resolveDestination } from "./destination.js";
import {
  selectionAddress,
  addressDrafts,
  type WorkbookPresenter,
} from "./workbook-presenter.js";

type Snapshot = ReturnType<WorkbookPresenter["getSnapshot"]>;

/** The text and validation state of one worksheet address field. */
export type NameBoxState = Readonly<{
  /** A local label or the uncommitted input, including invalid input. */
  text: string;
  /** Empty until a submission fails. Never becomes a cell validation error. */
  error: string;
  /** Cell entry and paste review take precedence over address entry. */
  disabled: boolean;
}>;

// Retain only coordinates and the visible bounds. A long-lived draft should
// neither pin an old workbook nor disappear on a passive value change.
function target({ sheetId, selection, extent }: Snapshot, label: string) {
  return JSON.stringify([
    sheetId,
    selection.row,
    selection.column,
    extent.row,
    extent.column,
    label,
  ]);
}

type Draft = { target: string; text: string; error: string; stale?: boolean };

// A subscriber may leave and return to the same selection before the next
// listener runs. Retire affected drafts before any host callback. Only
// presenters with active address input pay for comparing their targets.
export class ActiveDrafts extends Set<Draft> {
  update(state: Snapshot) {
    const next =
      state.mode === "navigate"
        ? target(state, selectionAddress(state))
        : undefined;
    for (const draft of this) {
      if (draft.target !== next) {
        draft.stale = true;
        this.delete(draft);
      }
    }
  }
}
const inactive = /* @__PURE__ */ Object.freeze({
  text: "",
  error: "",
  disabled: true,
});

/** Create a browser-independent name box for one presenter. The address
 * draft is local to this field. Read after each input and presenter update.
 * An unrecognized name never creates a range automatically.
 * @example
 * const box = createNameBox(presenter);
 * box.input("'Q1 Sales'!B2:E5");
 * const result = box.submit();
 * if (!result) console.log(box.read().error);
 * box.dispose();
 */
export function createNameBox(presenter: WorkbookPresenter) {
  return bind(presenter);
}

function bind(presenter: WorkbookPresenter | undefined) {
  let draft: Draft | undefined;
  function cancel() {
    if (presenter && draft) {
      const key = presenter.assertSelection;
      const group = addressDrafts.get(key);
      group?.delete(draft);
      if (!group?.size) addressDrafts.delete(key);
    }
    draft = undefined;
  }
  function current() {
    if (!presenter || presenter.isDisposed()) return;
    const state = presenter.getSnapshot();
    if (
      draft &&
      (draft.stale ||
        state.mode !== "navigate" ||
        draft.target !== target(state, selectionAddress(state)))
    )
      cancel();
    return state;
  }
  return {
    /** Read the field after an input, cancellation, submission or view update. */
    read(): NameBoxState {
      const state = current();
      if (!state) return inactive;
      return Object.freeze({
        text: draft?.text ?? selectionAddress(state),
        error: draft?.error ?? "",
        disabled: state.mode !== "navigate",
      });
    },
    /** Replace the private draft. Ignored while disabled. */
    input(text: string) {
      const state = current();
      if (!presenter || state?.mode !== "navigate") return;
      cancel();
      draft = {
        target: target(state, selectionAddress(state)),
        text,
        error: "",
      };
      const key = presenter.assertSelection;
      let group = addressDrafts.get(key);
      if (!group) addressDrafts.set(key, (group = new ActiveDrafts()));
      group.add(draft);
    },
    /** Discard the address draft without affecting cell selection or history. */
    cancel,
    /** Resolve at the current revision. On a cross-sheet jump the optional
     * synchronous callback can save the outgoing sheet's scroll position.
     * Only a still-current result may request focus. Returns undefined on
     * failure, supersession, pending editing or disposal. Read for details. */
    submit(beforeSwitch?: (outgoing: string) => void): Snapshot | undefined {
      const state = current();
      if (!presenter || state?.mode !== "navigate") return;
      try {
        presenter.assertSelection(state);
      } catch {
        // During change delivery a newer revision may be pending. Retry
        // after publication, without saving a viewport or moving focus.
        return;
      }
      const request = draft;
      if (!request || request.text.trim() === selectionAddress(state)) {
        cancel();
        return state;
      }
      try {
        const place = resolveDestination(state, request.text);
        if (place.kind === "unknown")
          throw RangeError(
            "Unknown name. Enter a cell or range such as B2:E5.",
          );
        if (place.sheetId !== state.sheetId) beforeSwitch?.(state.sheetId);
        if (request !== draft || request.stale || !presenter) return;
        const landed = presenter.navigate(state, place);
        if (draft === request) cancel();
        if (presenter && !draft) return landed;
      } catch (error) {
        if (request === draft)
          request.error =
            error instanceof Error ? error.message : "Unable to navigate.";
      }
    },
    /** Release the presenter and discard local input. Idempotent. */
    dispose() {
      cancel();
      presenter = undefined;
    },
  };
}
