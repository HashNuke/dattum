import { useLayoutEffect, useRef, useState } from "react";
import { storedCells, projectWorksheet, type Workbook } from "@dattum/core";
import { save } from "./save";

export function FormattedCopy({
  book,
  disabled,
}: {
  book: Workbook;
  disabled: boolean;
}) {
  const active = useRef<AbortController | null>(null);
  const [message, set] = useState(""),
    [running, busy] = useState(false);
  useLayoutEffect(
    () => () => {
      active.current?.abort();
      active.current = null;
    },
    [],
  );
  async function download() {
    const job = new AbortController();
    active.current = job;
    const { signal } = job;
    busy(true);
    set("Writing revision " + book.revision);
    try {
      const { exportXlsx, importXlsx } = await import("@dattum/xlsx");
      const bytes = await exportXlsx(book, {
        mode: "formatted",
        source: "new",
        blocked: [],
        signal,
      });
      const { workbook, warnings, blocked } = await importXlsx(bytes, {
        signal,
      });
      if (signal.aborted) return;
      if (
        blocked.length ||
        warnings.some(
          (w) =>
            !w.startsWith("Only recognized") && !w.startsWith("Column widths"),
        ) ||
        workbook.dateSystem !== book.dateSystem ||
        JSON.stringify([...storedCells(book.sheets[0])]) !==
          JSON.stringify([...storedCells(workbook.sheets[0])])
      )
        throw Error("Unable to reopen all formats");
      const at = { row: 1, column: 0 };
      const row = projectWorksheet(workbook, workbook.sheets[0].id, at, {
        ...at,
        rows: 1,
        columns: 2,
      }).rows[0];
      save(bytes, "formatted-sales.xlsx");
      set(
        book.layout?.length || book.formats?.some((r) => r.appearance)
          ? "Reopened values only · inspect styles and layout in Calc"
          : "Reopened " +
              workbook.dateSystem +
              " · " +
              row.cells.map((c) => c.text).join(" · "),
      );
    } catch (e) {
      if (!signal.aborted)
        set(e instanceof Error ? e.message : "Download failed");
    } finally {
      if (active.current === job) {
        active.current = null;
        busy(false);
      }
    }
  }
  return (
    <div className="agent-actions">
      <button onClick={download} disabled={disabled || running}>
        Download formatted XLSX
      </button>
      {running && (
        <button
          onClick={() => {
            active.current?.abort();
            set("Cancelled");
          }}
        >
          Cancel download
        </button>
      )}
      <span role="status">{message}</span>
    </div>
  );
}
