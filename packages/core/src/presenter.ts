import { localFormats, writable } from "./formatters.js";
import { selectionBand, reorder, type SelectionBand } from "./selection.js";
import {
  address,
  columnName,
  fieldAt,
  readCell,
  SELECT_CELL_COMMAND,
  SET_CELL_COMMAND,
  SET_FIELD_COMMAND,
  SORT_COMMAND,
  RESET_SORT_COMMAND,
  type Cell,
  type Editor,
  type EditorState,
  type Field,
} from "./index.js";

/** Browser-independent interactions accepted by a grid presenter. */
export type GridAction =
  | { type: "select"; position: Cell; extend?: boolean }
  | {
      type: "navigate";
      extend?: boolean;
      direction: "left" | "right" | "up" | "down";
    }
  | { type: "beginEdit"; position?: Cell; text?: string }
  | { type: "changeDraft"; text: string }
  | { type: "commit"; blur?: boolean }
  | { type: "cancel" }
  | { type: "sort"; field: string; descending?: boolean };

/** Local pending text and the original target used to guard concurrent edits. */
export type GridDraft = Readonly<{
  position: Cell;
  target: Field | Cell;
  label: string;
  original: string;
  text: string;
  error?: "conflict" | "rejected";
}>;

/** Immutable display state. A new focus ID requests one focus change in this view. */
export interface GridSnapshot {
  readonly label: string;
  readonly headers: readonly string[];
  /** Immutable source used by this projection, including its row order. */
  readonly data: EditorState["data"];
  readonly rows: number;
  readonly display: Readonly<{
    /** Read display text from this snapshot, even after subsequent edits. */
    read: (cell: Cell) => string;
  }>;
  readonly selection: Cell;
  readonly band: SelectionBand;
  readonly selectionLabel: string;
  readonly draft: GridDraft | null;
  readonly sort: EditorState["sort"];
  readonly focus: Readonly<{
    kind: "cell" | "input";
    selectAll: boolean;
    id: number;
  }> | null;
  readonly actions: readonly GridAction["type"][];
}

/** Per-view editing state over a shared editor session. */
export interface GridPresenter {
  readonly formatters: import("./formatters.js").CellFormatters;
  /** The host owns this instance and may share it across views. */
  readonly editor: Editor;
  /** Read the latest projection. Repeated reads reuse the same snapshot. */
  getSnapshot(): GridSnapshot;
  /** Listen for projection changes. Returns cleanup. */
  subscribe(listener: () => void): () => void;
  /** Return whether the requested interaction succeeded. */
  send(action: GridAction): boolean;
  /** Stop listening to the editor. Further actions return false. */
  dispose(): void;
}

function targetValue(state: EditorState, draft: GridDraft) {
  const { data } = state;
  if ("id" in draft.target) {
    const { id, field } = draft.target;
    if (data.kind !== "table") return undefined;
    const row = data.rows[draft.position.row];
    return (
      row?.id === id ? row : data.rows.find((record) => record.id === id)
    )?.[field];
  }
  return readCell(state, draft.target);
}

/**
 * Create a browser-free presenter for one view. Selection and sorting belong to the
 * editor. Each presenter owns a draft, including the identity captured before sorting.
 * @example
 * ```ts
 * const view = createGridPresenter(editor);
 * view.send({type:"beginEdit", text:"Tea"});
 * view.send({type:"commit"});
 * view.dispose();
 * ```
 */
export function createGridPresenter(editor: Editor): GridPresenter {
  const listeners = new Set<() => void>();
  let disposed = false;
  let draft: GridDraft | null = null;
  let focus: GridSnapshot["focus"] = null;
  let state = editor.getState();
  let band = selectionBand(state.selection);
  const data = state.data;
  const label = data.kind === "table" ? "Data grid" : "Spreadsheet";
  const headers = Object.freeze(
    Array.from({ length: state.columns }, (_, i) =>
      data.kind === "table" ? data.columns[i].title : columnName(i),
    ),
  );
  const idle: GridAction["type"][] = ["select", "navigate", "beginEdit"];
  const editing: GridAction["type"][] = ["changeDraft", "commit", "cancel"];
  if (data.kind === "table") {
    idle.push("sort");
    editing.push("sort");
  }
  Object.freeze(idle);
  Object.freeze(editing);
  const formats = localFormats(editor, refresh);
  const project = (source: EditorState) => {
    const format = formats.format;
    return Object.freeze({
      format,
      read: (cell: Cell) => {
        const fallback = readCell(source, cell);
        const { data } = source;
        return data.kind === "table"
          ? format(fieldAt(data, cell), fallback, fallback)
          : format(
              { row: cell.row, column: cell.column },
              data.cells[address(cell)],
              fallback,
            );
      },
    });
  };
  let display = project(state);
  function snapshot(): GridSnapshot {
    const { selection, sort, rows } = state;
    return Object.freeze({
      headers,
      data: state.data,
      rows,
      display,
      selection,
      band,
      sort,
      draft,
      focus,
      label,
      selectionLabel: address(selection),
      actions: draft ? editing : idle,
    });
  }
  let current = snapshot();
  function refresh() {
    const next = editor.getState();
    if (
      next === state &&
      draft === current.draft &&
      focus === current.focus &&
      formats.format === display.format
    )
      return;
    if (
      next.data.kind === "table" &&
      state.data.kind === "table" &&
      next.data.rows !== state.data.rows
    ) {
      band = reorder(band, state.data.rows, next.data.rows);
    }
    if (
      next.selection.row !== band.anchor.row ||
      next.selection.column !== band.anchor.column
    )
      band = selectionBand(next.selection);
    if (next.data !== state.data || formats.format !== display.format) {
      display = project(next);
      if (draft && "id" in draft.target && next.data.kind === "table") {
        const id = draft.target.id;
        if (next.data.rows[draft.position.row]?.id !== id) {
          const row = next.data.rows.findIndex((record) => record.id === id);
          draft =
            row < 0
              ? Object.freeze({ ...draft, error: "conflict" as const })
              : Object.freeze({
                  ...draft,
                  position: Object.freeze({ ...draft.position, row }),
                });
        }
      }
    }
    state = next;
    current = snapshot();
    for (const listener of [...listeners]) listener();
  }
  // Coalesce a synchronous editor notification with its local draft/focus change.
  let sending = false;
  const stop = editor.subscribe(() => {
    if (!sending) refresh();
  });
  function request(kind: "cell" | "input", selectAll = false) {
    focus = Object.freeze({ kind, selectAll, id: (focus?.id ?? 0) + 1 });
  }
  function select(position: Cell) {
    if (!editor.dispatchCommand(SELECT_CELL_COMMAND, position)) return false;
    const actual = editor.getState().selection;
    return actual.row === position.row && actual.column === position.column;
  }
  function apply(action: GridAction): boolean {
    // A subscriber registered before this presenter may send during dispatch.
    if (editor.getState() !== state) refresh();
    const live = editor.getState();
    const { row, column } = band.extent;
    switch (action.type) {
      case "sort": {
        if (
          action.descending === undefined &&
          live.sort?.field === action.field &&
          live.sort.descending
        )
          return editor.dispatchCommand(RESET_SORT_COMMAND, undefined);
        const descending =
          action.descending ??
          (live.sort?.field === action.field && !live.sort.descending);
        return editor.dispatchCommand(SORT_COMMAND, {
          field: action.field,
          descending,
        });
      }
      case "select":
      case "navigate": {
        const position =
          action.type === "select"
            ? action.position
            : {
                row:
                  row +
                  Number(action.direction === "down") -
                  Number(action.direction === "up"),
                column:
                  column +
                  Number(action.direction === "right") -
                  Number(action.direction === "left"),
              };
        if (action.extend) {
          if (
            !Number.isInteger(position.row) ||
            !Number.isInteger(position.column) ||
            position.row < 0 ||
            position.column < 0 ||
            position.row >= live.rows ||
            position.column >= live.columns
          )
            return false;
          band = selectionBand(live.selection, position);
        } else {
          if (!select(position)) return false;
          band = selectionBand(position);
        }
        request("cell");
        return true;
      }
      case "beginEdit": {
        if (action.position && !select(action.position)) return false;
        const source = editor.getState();
        band = selectionBand(source.selection);
        const position = source.selection;
        const target =
          source.data.kind === "table"
            ? Object.freeze(fieldAt(source.data, position))
            : position;
        const original = readCell(source, position);
        draft = Object.freeze({
          position,
          target,
          original,
          text: action.text ?? original,
          label:
            "id" in target ? target.id + " " + target.field : address(position),
        });
        request("input", action.text === undefined);
        return true;
      }
      case "changeDraft":
        if (!draft) return false;
        if (draft.text !== action.text)
          draft = Object.freeze({
            ...draft,
            text: action.text,
            error: undefined,
          });
        return true;
      case "commit": {
        if (!draft) return false;
        const { target, text, original } = draft;
        if (text !== original) {
          const conflict = targetValue(live, draft) !== original;
          const accepted =
            !conflict &&
            ("id" in target
              ? editor.dispatchCommand(SET_FIELD_COMMAND, {
                  ...target,
                  value: text,
                })
              : editor.dispatchCommand(SET_CELL_COMMAND, {
                  ...target,
                  value: text,
                }));
          if (!accepted || targetValue(editor.getState(), draft) !== text) {
            draft = Object.freeze({
              ...draft,
              error: conflict ? ("conflict" as const) : ("rejected" as const),
            });
            if (!action.blur) request("input");
            return false;
          }
        }
        draft = null;
        if (!action.blur) request("cell");
        return true;
      }
      case "cancel":
        draft = null;
        request("cell");
        return true;
    }
  }
  return {
    editor,
    formatters: formats.api,
    getSnapshot: () => current,
    subscribe(listener) {
      if (!disposed) listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    send(action) {
      writable(editor);
      if (disposed || sending || !current.actions.includes(action.type))
        return false;
      sending = true;
      try {
        return apply(action);
      } finally {
        sending = false;
        refresh();
      }
    },
    dispose() {
      formats.dispose();
      if (disposed) return;
      disposed = true;
      stop();
      listeners.clear();
    },
  };
}
