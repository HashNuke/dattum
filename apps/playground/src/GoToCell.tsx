import { address, type WorkbookPresenter } from "@dattam/core";
import { useLayoutEffect, useRef, useState } from "react";
import { parseDestination } from "./go-to";

/** Leave the existing selection alone on invalid input or Escape. */
export function GoToCell({
  presenter,
  close,
}: {
  presenter: WorkbookPresenter;
  close: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const field = useRef<HTMLInputElement>(null);
  const [initial] = useState(presenter.getSnapshot);
  const [error, setError] = useState("");
  useLayoutEffect(() => {
    dialog.current!.showModal();
    field.current!.select();
  }, []);
  return (
    <dialog
      className="workspace-guide go-to"
      aria-label="Go to cell"
      onClose={close}
      ref={dialog}
    >
      <h1>Go to cell</h1>
      <form
        onSubmit={(event) => {
          event.preventDefault();
          if (presenter.isDisposed() || presenter.getSnapshot() !== initial) {
            setError("The sheet changed. Cancel and open Go to cell again.");
            return;
          }
          let at;
          try {
            at = parseDestination(field.current!.value);
          } catch (error) {
            setError((error as Error).message);
            field.current!.select();
            return;
          }
          presenter.select(at);
          dialog.current!.close();
        }}
      >
        <label>
          Cell address
          <input
            ref={field}
            defaultValue={address(initial.selection)}
            spellCheck={false}
            autoComplete="off"
            aria-invalid={!!error}
          />
        </label>
        {error && <p role="alert">{error}</p>}
        <button type="button" onClick={() => dialog.current?.close()}>
          Cancel
        </button>
        <button type="submit">Go</button>
      </form>
    </dialog>
  );
}
