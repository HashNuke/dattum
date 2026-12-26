/**
 * Local editing history for one formula-aware text field. Bind one per input
 * element. Drop it on unmount. Up to 100 states of 8,193 UTF-16 code units
 * retain their intent so native text undo can distinguish pasted literals
 * from typed formulas. Unknown restores are literal. No workbook writes.
 */
export interface FormulaInput {
  /** Record the selection start before a user edit, including a manual line break. */
  select(start: number): void;
  /** Send the post-edit value, caret and input metadata. Supply a typed
   * character only for direct text insertion, never for paste or composition. */
  change(text: string, caret: number, kind?: string, typed?: string): void;
}

type Step = { text: string; formula: boolean };
type State = Step & { token?: object };

/** Use a separate cursor for each field. Text alone cannot identify intent. */
export function formulaInput(
  read: () => State,
  write: (text: string, intent?: "formula") => void,
): FormulaInput {
  const steps: Step[] = [];
  let cursor = -1;
  let previous: object | undefined;
  let start = 0;
  function push(text: string, formula: boolean) {
    steps.splice(cursor + 1);
    // Oversized drafts can still be corrected, but are never restored from
    // history as formulas. The parser accepts at most 8,192 source units.
    if (text.length > 8193) {
      steps.length = 0;
    } else {
      steps.push({ text, formula });
      if (steps.length > 100) steps.shift();
    }
    cursor = steps.length - 1;
  }
  function restore(text: string, direction: 1 | -1) {
    for (
      let i = cursor + direction;
      i >= 0 && i < steps.length;
      i += direction
    ) {
      if (steps[i].text === text) {
        cursor = i;
        return steps[i].formula;
      }
    }
    cursor = -1;
    push(text, false);
    return false;
  }
  return {
    select(at) {
      start = at;
    },
    change(text, caret, kind, typed) {
      const state = read();
      // A rejected commit puts the original draft back. A different field,
      // selection or host edit creates a different draft object.
      if (!previous || previous !== state.token) {
        cursor = -1;
        push(state.text, state.formula);
      }
      let formula: boolean;
      if (kind === "historyUndo" || kind === "historyRedo") {
        formula = restore(text, kind === "historyUndo" ? -1 : 1);
      } else {
        // Backspace can consume a word. The earlier of the two carets is
        // the modified boundary for a deletion, including on mobile.
        const retained = state.formula && Math.min(start, caret) > 0;
        const direct =
          kind === "insertText" && typed === "=" && start === 0 && caret === 1;
        formula = text.startsWith("=") && (retained || direct);
        push(text, formula);
      }
      start = 0;
      write(text, formula ? "formula" : undefined);
      previous = read().token;
    },
  };
}
