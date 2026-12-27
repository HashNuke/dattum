import { useState, useSyncExternalStore } from "react";
import {
  address,
  projectWorksheetOrder,
  type WorkbookPresenter,
  type WorksheetOrder,
} from "@dattum/core";

const area = { row: 0, column: 0, rows: 5, columns: 5, header: true };
export function OrderedRange({
  presenter,
  focus,
}: {
  presenter: WorkbookPresenter;
  focus: () => void;
}) {
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  const [order, setOrder] = useState<WorksheetOrder>();
  const view = projectWorksheetOrder(state, area, order);
  return (
    <details className="ordered">
      <summary>Sort worksheet rows</summary>
      <p>
        Inventory A1:E5 uses row 1 as headers. Choose a column to sort the view.
        Choose a value to edit its original cell above. Formula caches can be
        stale and cannot be sort keys.
      </p>
      <button onClick={() => setOrder(undefined)}>Source order</button>
      {view.reason && <p role="status">{view.reason}</p>}
      <div className="typed-records">
        <table aria-label="Inventory in view order">
          <thead>
            <tr>
              <th>Row</th>
              {view.headers.map(({ column, title, disabled }) => {
                const active = view.order?.column === column;
                const descending = active && view.order?.descending;
                return (
                  <th
                    key={column}
                    aria-sort={
                      active
                        ? descending
                          ? "descending"
                          : "ascending"
                        : undefined
                    }
                  >
                    <button
                      title={disabled}
                      disabled={!!disabled}
                      aria-label={title}
                      onClick={() =>
                        setOrder(
                          descending
                            ? undefined
                            : { column, descending: active },
                        )
                      }
                    >
                      {title}
                      {active ? (descending ? " ↓" : " ↑") : ""}
                    </button>
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {view.rows.map(({ row, cells }) => (
              <tr key={row}>
                <th scope="row">{row + 1}</th>
                {cells.map((cell) => (
                  <td key={cell.column}>
                    <button
                      disabled={state.mode !== "navigate"}
                      title={address(cell)}
                      aria-pressed={cell.selected}
                      onClick={() => {
                        presenter.select(cell);
                        focus();
                      }}
                    >
                      {cell.text || "Blank"}
                    </button>
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </details>
  );
}
