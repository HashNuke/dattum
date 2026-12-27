import { resolveDestination, sheetLabels, visibleSheets } from "@dattum/core";
import { SheetStrip } from "@dattum/react";
import "@dattum/dom/sheets.css";
import type { XlsxDialect } from "@dattum/xlsx";
import { EditedCopy } from "./EditedCopy";
import { WorkbookSource } from "./WorkbookSource";
import { useSheetVisibility } from "./visibility-controls";
import type { SheetVisibilityCommands } from "@dattum/core";
import { parseDestination } from "./go-to";
import { DeveloperDetails } from "./DeveloperDetails";
import { save } from "./save";
import metadataUrl from "../../../packages/xlsx/fixtures/metadata-transitional.xlsx?url&inline";
import productUrl from "../../../packages/xlsx/fixtures/labels-transitional.xlsx?url&inline";
import openingUrl from "../../../packages/xlsx/fixtures/opening-transitional.xlsx?url&inline";
import dimensionsUrl from "../../../packages/xlsx/fixtures/dimensions-transitional.xlsx?url&inline";
import hiddenUrl from "../../../packages/xlsx/fixtures/hidden-links-transitional.xlsx?url&inline";
import zip64Url from "../../../packages/xlsx/fixtures/zip64/Always-stream.xlsx?url&inline";
import alternateUrl from "../../../packages/xlsx/fixtures/alternate-transitional.xlsx?url&inline";
import sampleUrl from "../../../packages/xlsx/fixtures/formulas.xlsx?url&inline";
import { inspectExpression, readStoredCell } from "@dattum/core";
import { CopyPanel } from "./CopyPanel";
import {
  bindCellEditing,
  bindGridCopy,
  bindFormulaBar,
  bindNameBox,
  type FormulaBarBinding,
  type SheetStripOptions,
  type NameBoxOptions,
} from "@dattum/dom";
import { dimensions, useResizeHandles } from "./sizing";
import { bindRangeDrag, handleLineBreak } from "@dattum/dom";
import { FixtureEvidence } from "./FixtureEvidence";
import {
  useId,
  useMemo,
  useEffect,
  useLayoutEffect,
  useSyncExternalStore,
  useRef,
  useState,
  type ReactNode,
} from "react";
import { projectWorksheet, address, type Cell } from "@dattum/core";
import { windowAt, jumpTo } from "./window";
import {
  readLocalXlsx,
  fileProblem,
  dataOnlyPlan,
  untilCancelled,
  type Codec,
  type ImportedSession as Session,
  type SheetSession,
} from "./local-xlsx";
export type { SheetSession } from "./local-xlsx";

function useFile(codec?: Codec) {
  const [ready, setReady] = useState(codec);
  const [session, setSession] = useState<Session>();
  useEffect(() => () => session?.presenter.dispose(), [session]);
  const [status, setStatus] = useState("");
  const [busy, setBusy] = useState(false);
  const pending = useRef<AbortController | null>(null);
  useEffect(() => {
    let alive = true;
    if (!codec)
      void import("./workbook-codec.js").then(
        (m) => {
          if (alive) setReady(m);
        },
        () => {
          if (alive) setStatus("Could not load XLSX support. Reload to retry.");
        },
      );
    return () => {
      alive = false;
      pending.current?.abort();
      pending.current = null;
    };
  }, [codec]);
  function cancel() {
    pending.current?.abort();
    pending.current = null;
    setBusy(false);
    setStatus("Import cancelled");
  }
  async function open(file: File, loaded = "Opened locally") {
    if (!ready) return;
    pending.current?.abort();
    const job = new AbortController();
    pending.current = job;
    setBusy(true);
    setStatus("Reading file…");
    try {
      const opened = await readLocalXlsx(file, ready, job.signal, () =>
        setStatus("Opening workbook…"),
      );
      if (pending.current !== job) {
        opened.presenter.dispose();
        return;
      }
      setSession(opened);
      setStatus(loaded);
    } catch (error) {
      if (pending.current !== job) return;
      const problem = fileProblem(error);
      if (pending.current === job) setStatus(problem.message);
    } finally {
      if (pending.current === job) {
        pending.current = null;
        setBusy(false);
      }
    }
  }
  return {
    ready,
    session,

    status,
    busy,
    cancel,
    open,
    close() {
      setSession(undefined);
      setStatus("");
    },
  };
}

/** Keep the last successful import alive across playground mode switches. */
export function WorkbookPanel({
  children,
  active = true,
  codec,
}: {
  children: ReactNode;
  active?: boolean;
  codec?: Codec;
}) {
  const model = useFile(codec);
  const picker = useRef<HTMLInputElement>(null);
  if (!active) return children;
  const { session } = model;
  return (
    <>
      <div className="file-bar">
        <input
          hidden
          type="file"
          accept=".xlsx"
          ref={picker}
          onChange={(event) => {
            const file = event.target.files?.[0];
            event.target.value = "";
            if (file) void model.open(file);
          }}
        />
        <button disabled={!model.ready} onClick={() => picker.current?.click()}>
          Open XLSX
        </button>
        {!session && (
          <div
            className="file-samples"
            role="group"
            aria-label="Sample workbooks"
          >
            {[
              {
                url: sampleUrl,
                name: "formulas.xlsx",
                label: "Open formula sample",
              },
              {
                url: alternateUrl,
                name: "alternate-transitional.xlsx",
                label: "Open compatibility sample",
                // Only this exact bundled sample has an independent Calc check.
                loaded:
                  "B1 opened as 5 here and 37 in LibreOffice Calc 26.2.7.3. Calc used the fallback value.",
              },
              {
                url: metadataUrl,
                name: "metadata-transitional.xlsx",
                label: "Open metadata sample",
                loaded:
                  "Change A2 to Tea and B1 to 8. Choose Check edited copy to review both changes and keep the formatting.",
              },
              {
                url: productUrl,
                name: "Products.xlsx",
                label: "Open product sample",
                loaded:
                  "Change A1 to Mocha. A2 and Catalog!A3 should still say Coffee. Choose Check edited copy.",
              },
              {
                url: openingUrl,
                name: "Catalog.xlsx",
                label: "Open saved tab sample",
                loaded:
                  "This file opens on Catalog. Switch to Orders, then choose Go to Catalog in the workbook details.",
              },
              {
                url: dimensionsUrl,
                name: "Catalog range.xlsx",
                label: "Open saved range sample",
                loaded:
                  "Catalog lists A1 as its saved range. Choose Go to F9 in the workbook details to find Water.",
              },
              {
                url: zip64Url,
                name: "Orders-ZIP64.xlsx",
                label: "Open ZIP64 sample",
                loaded:
                  "Choose Inspect file to see the ZIP64 entries. Change B1 from 5 to 8, then choose Check edited copy.",
              },
              {
                url: hiddenUrl,
                name: "Catalog and orders.xlsx",
                label: "Open hidden sheets sample",
                loaded:
                  "Open Hidden sheets and choose Rates, then select its tab. Undo hides it again. Change Orders!B2 from 5 to 8 to see a stale saved total on Catalog. Review the original before sharing.",
              },
            ].map(({ url, name, label, loaded }) => (
              <button
                key={name}
                disabled={!model.ready || model.busy}
                onClick={() => {
                  const bytes = Uint8Array.from(atob(url.split(",")[1]), (c) =>
                    c.charCodeAt(0),
                  );
                  void model.open(new File([bytes], name), loaded);
                }}
              >
                {label}
              </button>
            ))}
          </div>
        )}
        {model.busy ? (
          <button onClick={model.cancel}>Cancel import</button>
        ) : (
          session && <button onClick={model.close}>Return to sample</button>
        )}
        <span role="status">
          {model.status ||
            (model.ready ? "Ready for offline use" : "Loading XLSX…")}
        </span>
      </div>
      {session ? (
        <WorkbookView key={session.importId} session={session} />
      ) : (
        children
      )}
    </>
  );
}
export function WorkbookView({
  session,
  inspector = true,
  controls,
  addressOptions,
  reveal,
  jump,
}: {
  session: Session | SheetSession;
  inspector?: boolean;
  controls?: ReactNode;
  /** Share viewport and workbook activation hooks with the sheet strip. */
  addressOptions?: Pick<NameBoxOptions, "beforeSwitch" | "hold">;
  /** Reveal a selection without moving keyboard focus out of a newly opened pane. */
  reveal?: number;
  /** Focus an externally selected cell after the virtual window catches up. */
  jump?: number;
}) {
  const { presenter } = session;
  const [firstGridMs, setFirstGridMs] = useState(session.firstGridMs);
  useLayoutEffect(() => {
    // The first committed grid can accept interaction at this point, before paint.
    session.firstGridMs ??= performance.now() - session.started;
    setFirstGridMs(session.firstGridMs);
  }, [session]);
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  const { book, sheetId, extent: selection } = state;
  const sheets = visibleSheets(book);
  const sheet = sheets.find((sheet) => sheet.id === sheetId)!;
  const viewport = useRef<HTMLDivElement>(null);
  const compact = !!controls;
  // The main spreadsheet owns its own strip and shares it with its View
  // menu. Only the standalone inspector needs a second set of controls.
  const { commands: visibility } = useSheetVisibility(
    presenter,
    !compact && "original" in session ? session.visibility : undefined,
  );
  const tabs = useMemo<SheetStripOptions>(
    () => ({
      visibility,
      unavailable: visibility
        ? "New sheets cannot be added to imported files"
        : "Sheet structure is read-only in this view",
      beforeSwitch(id) {
        const node = viewport.current;
        if (node) session.scroll.set(id, [node.scrollLeft, node.scrollTop]);
      },
      onActivate(id) {
        const node = viewport.current;
        if (!node) return;
        node.focus({ preventScroll: true });
        // The focused demo can be taller than a landscape phone. Wait for
        // the restored virtual window, then move only the page. Scrolling
        // the grid again would overwrite the user's per-sheet position.
        const win = node.ownerDocument.defaultView;
        win?.requestAnimationFrame(() => {
          if (
            node !== viewport.current ||
            session.presenter.isDisposed() ||
            session.presenter.getSnapshot().sheetId !== id
          )
            return;
          const target = node.ownerDocument.activeElement;
          if (!target || !node.contains(target)) return;
          const box = target.getBoundingClientRect();
          if (box.top < 0 || box.bottom > win.innerHeight)
            win.scrollBy(
              0,
              box.top -
                (win.innerHeight - Math.min(box.height, win.innerHeight)) / 2,
            );
        });
      },
    }),
    [session, visibility],
  );
  useLayoutEffect(
    () => bindGridCopy(viewport.current!, presenter),
    [presenter],
  );
  useLayoutEffect(
    () =>
      bindRangeDrag(
        viewport.current!.querySelector("table")!,
        (td) => ({
          row: Number(td.dataset.row),
          column: Number(td.dataset.column),
        }),
        (position, extend) => {
          if (presenter.getSnapshot().mode !== "navigate") return;
          if (extend) presenter.extend(position);
          else presenter.select(position);
          viewport.current?.focus({ preventScroll: true });
        },
      ),
    [presenter, sheetId],
  );
  const field = useRef<HTMLTextAreaElement>(null);
  const [jumpError, setJumpError] = useState("");
  const [frame, setFrame] = useState({
    width: 960,
    height: 540,
    left: 0,
    top: 0,
  });
  const formulaBar = useRef<FormulaBarBinding | null>(null);
  useLayoutEffect(() => {
    if (!compact) return;
    const binding = bindFormulaBar(field.current!);
    formulaBar.current = binding;
    return () => {
      formulaBar.current = null;
      binding.dispose();
    };
  }, [compact]);
  useLayoutEffect(() => formulaBar.current?.refresh());
  const axes = dimensions(session, sheetId, compact);
  const rows = Math.max(
    sheet.rows,
    state.selection.row + 1,
    selection.row + 1,
    axes.rows,
  );
  const columns = Math.max(
    sheet.columns,
    state.selection.column + 1,
    selection.column + 1,
    axes.columns,
  );
  // Shrinking the canvas on the first click can clamp both offsets and put
  // a different cell under the second click. Remember only committed views,
  // alongside per-sheet scroll and resizing. No empty cells are allocated.
  useLayoutEffect(() => {
    axes.rows = rows;
    axes.columns = columns;
  }, [axes, rows, columns]);
  const gutter = Math.max(axes.minGutter, 20 + 8 * String(rows).length);
  const size = {
    gutter,
    header: axes.rowHeight,
    heights: compact || axes.heights.overrideCount ? axes.heights : undefined,
    widths: compact || axes.widths.overrideCount ? axes.widths : undefined,
    rows,
    columns,
    width: frame.width,
    height: frame.height,
  };
  const layout = windowAt(size, frame.left, frame.top);
  useResizeHandles(viewport, axes, layout.window);
  const view = projectWorksheet(
    book,
    sheetId,
    state.selection,
    layout.window,
    state.format,
  );
  const selectedMounted = view.rows.some(
    (r) =>
      r.row === selection.row &&
      r.cells.some((c) => c.column === selection.column),
  );
  const gridFocused = useRef(false);
  useLayoutEffect(() => {
    // A recycled cell can disappear without a blur target. Keep the viewport
    // reachable so arrow keys still act on the presenter's selection.
    const node = viewport.current!;
    if (gridFocused.current && document.activeElement === document.body) {
      // A scrolled-out editor loses its DOM node. Keep the same uncommitted draft.
      if (state.mode === "edit") field.current?.focus({ preventScroll: true });
      else node.focus({ preventScroll: true });
    }
    if (document.activeElement === node && selectedMounted)
      node
        .querySelector<HTMLElement>("td[tabindex='0']")
        ?.focus({ preventScroll: true });
  });
  const requested = useRef<"jump" | "move" | "reveal" | null>(null);
  const addressLabel = useRef<HTMLElement>(null);
  const addressLanding = useRef<typeof state | null>(null);
  useLayoutEffect(() => {
    if (!compact) return;
    const binding = bindNameBox(addressLabel.current!, presenter, {
      ...addressOptions,
      onCancel() {
        const node = viewport.current;
        const cell = node?.querySelector<HTMLElement>('td[tabindex="0"]');
        (cell ?? node)?.focus({ preventScroll: true });
      },
      onNavigate(landing) {
        // The destination may be outside the current virtual window. Wait
        // for its cells to mount before handing focus back to the grid.
        addressLanding.current = landing;
        requested.current = "jump";
        setFrame((current) => ({ ...current }));
      },
    });
    return () => {
      addressLanding.current = null;
      binding.dispose();
    };
  }, [compact, presenter, addressOptions]);
  useLayoutEffect(
    () =>
      bindCellEditing(
        viewport.current!.querySelector("table")!,
        presenter,
        () => {
          requested.current = "move";
          setFrame((frame) => ({ ...frame }));
        },
        field.current!,
      ),
    [presenter, sheetId],
  );
  useLayoutEffect(() => {
    const node = viewport.current!;
    // Restore again after the first measurement constrains a very large
    // window. Its preliminary size can clamp a saved bottom-edge offset.
    const [left, top] = session.scroll.get(sheetId) ?? [0, 0];
    node.scrollTop = layout.restoreBottom && top > 0 ? node.scrollHeight : top;
    node.scrollLeft = left;
    if (layout.restoreBottom && top > 0)
      session.scroll.set(sheetId, [left, node.scrollTop]);
    let previousHeight = node.clientHeight;
    const measure = () => {
      // Expanding the formula bar can move the last visible row out of
      // view. Scroll before windowing unmounts the active editor, without
      // jumping back to a selection the user already scrolled away from.
      if (compact && node.clientHeight < previousHeight) {
        const cell = node.querySelector<HTMLElement>('td[tabindex="0"]');
        if (cell) {
          const bottom =
            cell.getBoundingClientRect().bottom -
            node.getBoundingClientRect().top;
          if (bottom <= previousHeight + 1 && bottom > node.clientHeight) {
            node.scrollTop += Math.ceil(bottom - node.clientHeight);
          }
        }
      }
      previousHeight = node.clientHeight;
      setFrame({
        width: node.clientWidth || 960,
        height: node.clientHeight || 540,
        left: node.scrollLeft,
        top: node.scrollTop,
      });
    };
    measure();
    const observer =
      typeof ResizeObserver === "undefined"
        ? undefined
        : new ResizeObserver(measure);
    observer?.observe(node);
    setJumpError("");
    return () => {
      observer?.disconnect();
    };
  }, [session, sheetId, layout.maxHeight, layout.restoreBottom, compact]);
  useLayoutEffect(() => {
    if (reveal) requested.current = "reveal";
  }, [reveal]);
  useLayoutEffect(() => {
    if (jump) requested.current = "jump";
  }, [jump]);
  useLayoutEffect(() => {
    if (!requested.current) return;
    if (addressLanding.current && addressLanding.current !== state) {
      addressLanding.current = null;
      requested.current = null;
      return;
    }
    const focus = requested.current !== "reveal";
    const node = viewport.current!;
    if (
      node.clientWidth &&
      node.clientHeight &&
      (node.clientWidth !== frame.width || node.clientHeight !== frame.height)
    ) {
      // Jump math needs the committed dimensions, including any new cap.
      setFrame({
        ...frame,
        width: node.clientWidth,
        height: node.clientHeight,
      });
      return;
    }
    const target = node.querySelector<HTMLElement>("td[tabindex='0']");
    if (requested.current === "jump" || !target) {
      const { left, top } = jumpTo(size, selection);
      if (focus) requested.current = "move";
      node.scrollLeft = left;
      node.scrollTop = top;
      if (node.scrollLeft !== frame.left || node.scrollTop !== frame.top) {
        session.scroll.set(sheetId, [node.scrollLeft, node.scrollTop]);
        setFrame({ ...frame, left: node.scrollLeft, top: node.scrollTop });
        return;
      }
    }
    const fromInspector = inspector && addressLanding.current === state;
    requested.current = null;
    addressLanding.current = null;
    if (target) {
      if (focus) target.focus({ preventScroll: true });
      const r = target.getBoundingClientRect(),
        box = node.getBoundingClientRect();
      const x = r.left - box.left,
        y = r.top - box.top;
      if (x < gutter) node.scrollLeft += x - gutter;
      else if (x + r.width > node.clientWidth)
        node.scrollLeft += x + r.width - node.clientWidth;
      if (y < axes.rowHeight) node.scrollTop += y - axes.rowHeight;
      else if (y + r.height > node.clientHeight)
        node.scrollTop += y + r.height - node.clientHeight;
      // On narrow screens the inspector sits below the grid. Scrolling the
      // virtual window alone can leave a focused correction above the page.
      if (fromInspector)
        target.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    }
  });
  function historyAction(change: () => void) {
    // When the last Undo or Redo entry is consumed the button disables
    // itself. Restore keyboard navigation on the grid that remains mounted.
    viewport.current?.focus({ preventScroll: true });
    change();
  }
  function moveTo(position: Cell, jump = false, extend = false) {
    if (
      position.row < 0 ||
      position.column < 0 ||
      position.row >= 1048576 ||
      position.column >= 16384
    )
      return;
    requested.current = jump ? "jump" : "move";
    if (extend) presenter.extend(position);
    else presenter.select(position);
    setFrame((current) => ({ ...current }));
  }
  return (
    <section
      style={inspector ? undefined : { gridTemplateColumns: "minmax(0, 1fr)" }}
    >
      <div className="work">
        <div className="bar">
          {controls ?? <h1>{session.name}</h1>}
          {!compact && (
            <form
              className="jump"
              onSubmit={(event) => {
                event.preventDefault();
                const input = event.currentTarget.elements.namedItem(
                  "address",
                ) as HTMLInputElement;
                if (state.mode !== "navigate") return;
                let dest: Cell;
                try {
                  if ("original" in session && input.value.includes("!")) {
                    // Resolve against visible tabs before switching. This
                    // single-cell control does not select multiple cells.
                    const target = resolveDestination(state, input.value);
                    if (
                      target.kind !== "range" ||
                      target.anchor.row !== target.extent.row ||
                      target.anchor.column !== target.extent.column
                    )
                      throw RangeError("Enter one cell, such as Orders!B2.");
                    if (target.sheetId !== state.sheetId)
                      tabs.beforeSwitch?.(state.sheetId);
                    const landing = presenter.navigate(state, target);
                    if (!landing) return;
                    setJumpError("");
                    addressLanding.current = landing;
                    requested.current = "jump";
                    setFrame((current) => ({ ...current }));
                    return;
                  }
                  dest = parseDestination(input.value);
                } catch (error) {
                  setJumpError((error as Error).message);
                  return;
                }
                setJumpError("");
                moveTo(dest, true);
              }}
            >
              <input
                disabled={state.mode !== "navigate"}
                aria-label="Go to cell"
                name="address"
                placeholder="A1"
              />
              <button disabled={state.mode !== "navigate"}>Go</button>
            </form>
          )}
          <button
            disabled={state.mode !== "navigate" || !state.canUndo}
            onClick={() => historyAction(presenter.undo)}
          >
            Undo
          </button>
          <button
            disabled={state.mode !== "navigate" || !state.canRedo}
            onClick={() => historyAction(presenter.redo)}
          >
            Redo
          </button>
        </div>
        {jumpError && <p role="alert">{jumpError}</p>}
        {!compact && <SheetStrip presenter={presenter} options={tabs} />}
        <form
          className="formula-bar"
          onSubmit={(event) => {
            event.preventDefault();
            presenter.commit();
          }}
        >
          <strong ref={addressLabel}>{view.inspector.address}</strong>
          <textarea
            rows={1}
            aria-label="Cell value"
            ref={field}
            readOnly={state.readOnly}
            value={
              state.readOnly
                ? view.inspector.source || view.inspector.text
                : state.draft
            }
            onChange={(event) => presenter.draft(event.target.value)}
            onKeyDown={(event) => {
              if (event.nativeEvent.isComposing) return;
              if (
                handleLineBreak(
                  event.currentTarget,
                  event.nativeEvent,
                  () => presenter.draft(event.currentTarget.value),
                  state.multiline,
                )
              )
                return;
              if (event.key === "Enter" && !event.shiftKey) {
                event.preventDefault();
                presenter.commit();
              }
              if (event.key === "Escape") presenter.cancel();
            }}
          />
          <button disabled={state.readOnly || !state.dirty}>Apply</button>
        </form>
        {state.error && <p role="alert">{state.error}</p>}
        <div
          className="dattum-viewport sheet-window"
          style={{ maxWidth: layout.maxWidth, maxHeight: layout.maxHeight }}
          ref={viewport}
          tabIndex={selectedMounted ? -1 : 0}
          onFocus={() => {
            gridFocused.current = true;
          }}
          onBlur={(event) => {
            if (
              event.relatedTarget &&
              !event.currentTarget.contains(event.relatedTarget as Node)
            )
              gridFocused.current = false;
          }}
          onKeyDown={(e) => {
            if (
              presenter.getSnapshot().mode !== "navigate" ||
              e.target instanceof HTMLTextAreaElement ||
              e.nativeEvent.isComposing
            )
              return;
            const delta: Record<string, number[]> = {
              ArrowLeft: [0, -1],
              ArrowRight: [0, 1],
              ArrowUp: [-1, 0],
              ArrowDown: [1, 0],
            };
            const move = delta[e.key];
            if (!move) return;
            e.preventDefault();
            moveTo(
              {
                row: selection.row + move[0],
                column: selection.column + move[1],
              },
              false,
              e.shiftKey,
            );
          }}

          onScroll={(event) => {
            const { scrollLeft: left, scrollTop: top } = event.currentTarget;
            session.scroll.set(sheetId, [left, top]);
            setFrame((current) => ({ ...current, left, top }));
          }}
        >
          <div
            style={{
              position: "relative",
              width: layout.width,
              height: layout.height,
            }}
          >
            <table
              role="grid"
              data-sheet-id={sheetId}
              style={{
                position: "absolute",
                left: layout.left,
                top: layout.top,
                width: layout.tableWidth,
              }}
              aria-rowcount={size.rows + 1}
              aria-colcount={size.columns + 1}

              className="dattum"
              aria-label={view.name}
            >
              <thead>
                <tr>
                  <th style={{ width: gutter, height: axes.rowHeight }} />
                  {view.headers.map((h, i) => (
                    <th
                      key={h}
                      aria-label={h}
                      style={{
                        height: axes.rowHeight,
                        width: axes.widths.size(layout.window.column + i),
                      }}
                    >
                      {h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {view.rows.map(({ row, cells }) => (
                  <tr
                    aria-rowindex={row + 2}
                    key={row}
                    style={
                      {
                        "--dattum-height": axes.heights.size(row) + "px",
                      } as React.CSSProperties
                    }
                  >
                    <th scope="row" aria-label={String(row + 1)}>
                      {row + 1}
                    </th>
                    {cells.map(({ column, text }) => (
                      <td
                        role="gridcell"
                        aria-colindex={column + 2}
                        key={column}
                        data-row={row}
                        data-column={column}
                        data-edges={state.band.edges({ row, column })}
                        aria-selected={
                          state.band.edges({ row, column }) !== undefined ||
                          undefined
                        }
                        tabIndex={
                          row === selection.row && column === selection.column
                            ? 0
                            : -1
                        }
                        onClick={(e) => {
                          if (e.shiftKey) presenter.extend({ row, column });
                          else presenter.select({ row, column });
                          e.currentTarget.focus();
                        }}
                      >
                        {text.replace(/\r\n?|\n/g, " ↵ ")}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
        {!controls && <CopyPanel view={presenter} />}
        {!("original" in session) && (
          <p>
            Mounted {address(layout.window)}:
            {address({
              row: layout.window.row + layout.window.rows - 1,
              column: layout.window.column + layout.window.columns - 1,
            })}{" "}
            · {layout.window.rows * layout.window.columns} cells. Ctrl, ⌘ or
            Shift with Enter inserts a line break.
          </p>
        )}
      </div>
      {inspector && (
        <aside>
          <h2>Selected cell · {view.inspector.address}</h2>
          <p>
            Drag a header edge to resize. Use arrows to adjust or Home to reset.{" "}
            {axes.heights.overrideCount} custom rows ·{" "}
            {axes.widths.overrideCount} custom columns
          </p>
          {state.band.count > 1 && (
            <p data-range>
              Anchor {address(state.selection)} · Active {address(state.extent)}{" "}
              · {state.band.count} cells
            </p>
          )}
          <dl>
            {Object.entries(view.inspector)
              .filter(([, v]) => v !== false && v !== "")
              .map(([k, v]) => (
                <div key={k}>
                  <dt>{k}</dt>
                  <dd>{String(v)}</dd>
                </div>
              ))}
          </dl>
          {"original" in session && (
            <>
              <h3>Workbook</h3>
              <Downloads
                session={session}
                visibility={visibility}
                onLocate={() => {
                  addressLanding.current = presenter.getSnapshot();
                  requested.current = "jump";
                  setFrame((current) => ({ ...current }));
                }}
              />
              <ExpressionInfo
                info={inspectExpression(
                  readStoredCell(sheet, state.selection),
                  book.contentRevision ?? state.revision,
                )}
              />
            </>
          )}
          {state.cacheStatus && <p>Formula cache is {state.cacheStatus}.</p>}
          <p>
            Double-click to edit in place. Press Enter to save or Escape to
            cancel. Formulas and errors are read-only.
          </p>
          {"original" in session &&
            [...session.blocked, ...session.warnings].map((w) => (
              <p key={w}>{w}</p>
            ))}
          {"original" in session && (
            <DeveloperDetails>
              <FixtureEvidence />
              <p>
                Mounted {address(layout.window)}:
                {address({
                  row: layout.window.row + layout.window.rows - 1,
                  column: layout.window.column + layout.window.columns - 1,
                })}{" "}
                · {layout.window.rows * layout.window.columns} cells.
                Shift+Enter inserts a line break.
              </p>
              <p
                data-decode-ms={session.decodeMs}
                data-delivery-ms={session.deliveryMs}
                data-first-grid-ms={firstGridMs}
              >
                {session.workbook.sheets.length} sheets ·{" "}
                {session.decodeMs.toFixed(1)} ms to decode ·{" "}
                {session.deliveryMs.toFixed(1)} ms delivery ·{" "}
                {firstGridMs?.toFixed(1)} ms to first grid
              </p>
              <p>
                Revision {state.revision} · {view.name}
              </p>
            </DeveloperDetails>
          )}
        </aside>
      )}
    </section>
  );
}

export function Downloads({
  session,
  onLocate,
  visibility,
}: {
  session: Session;
  onLocate?: () => void;
  visibility?: SheetVisibilityCommands;
}) {
  const [exportMs, setExportMs] = useState<number>();
  const [dialect, setDialect] = useState<XlsxDialect>();
  const radioGroup = useId();
  const [status, setStatus] = useState("");
  const [writingTab, setWritingTab] = useState<string>();
  const busy = writingTab !== undefined;
  const pending = useRef<AbortController | null>(null);
  const opener = useRef<HTMLButtonElement>(null);
  const submit = useRef<HTMLButtonElement>(null);
  const restore = useRef(false);
  // A background write can finish while the user is already editing another
  // cell. Return focus only if the closing control still owns it.
  function collapse(control: HTMLButtonElement | null) {
    restore.current =
      !!control && control.ownerDocument.activeElement === control;
    setDialect(undefined);
  }
  useLayoutEffect(() => {
    if (!dialect && restore.current) {
      restore.current = false;
      opener.current?.focus();
    }
  }, [dialect]);
  const { presenter } = session;
  const frame = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
    presenter.getSnapshot,
  );
  const { book, sheetId } = frame;
  const dirty = frame.mode !== "navigate";
  const { hidden, blocked, includeSheetDimensions } = dataOnlyPlan(
    session,
    book,
  );
  const sheets = visibleSheets(book);
  const remaining = book.sheets.length - sheets.length;
  const availability = visibility && session.visibility?.getSnapshot();
  const canShow = !dirty && !!availability?.canShow;
  async function choose(button: HTMLButtonElement) {
    // The trigger belongs to this file, even if a same-name import finishes
    // or the outer details dialog closes during the second dialog.
    const report = button.closest("dialog");
    const closed = () =>
      !button.isConnected ||
      (report !== null && !report.open) ||
      presenter.isDisposed();
    if (
      !visibility ||
      !canShow ||
      closed() ||
      presenter.getSnapshot() !== frame
    )
      return;
    try {
      const { show } = visibility;
      const context = { snapshot: frame, origin: "bar" as const };
      if (show.enabled && !show.enabled(context)) return;
      setStatus("");
      await show.run({ ...context, presenter, closed });
    } catch (error) {
      if (!closed())
        setStatus(
          error instanceof Error
            ? error.message
            : "The worksheet could not be shown.",
        );
    }
  }
  const tab = () => sheetLabels(sheets)(sheets.find((s) => s.id === sheetId)!);
  useLayoutEffect(() => {
    setDialect(undefined);
    setExportMs(undefined);
    setWritingTab(undefined);
    setStatus("");
    return () => {
      pending.current?.abort();
      pending.current = null;
    };
  }, [session]);
  async function write() {
    if (
      !dialect ||
      pending.current ||
      dirty ||
      blocked ||
      presenter.isDisposed() ||
      presenter.getSnapshot() !== frame
    )
      return;
    // Freeze the tab and the revision together. Navigation is harmless,
    // but an edit followed by Undo or a dismissed draft needs fresh consent.
    const drafts = session.getDraftRevision();
    const job = new AbortController();
    pending.current = job;
    setWritingTab(tab());
    setExportMs(undefined);
    setStatus("Writing copy…");
    try {
      const start = performance.now();
      const bytes = await untilCancelled(job.signal, () =>
        session.write(book, {
          mode: "data-only",
          dialect,
          activeSheetId: sheetId,
          ...(includeSheetDimensions && { includeSheetDimensions }),
          blocked: session.blocked,
          signal: job.signal,
        }),
      );
      if (pending.current !== job || presenter.isDisposed()) return;
      job.signal.throwIfAborted();
      if (
        session.source.getWorkbook() !== book ||
        session.source.getChangeRevision() !== frame.revision ||
        session.getDraftRevision() !== drafts
      ) {
        setStatus("Workbook changed. Review the copy and confirm again.");
        return;
      }
      setExportMs(performance.now() - start);
      save(
        bytes,
        dialect === "strict"
          ? "workbook-data-strict.xlsx"
          : "workbook-data.xlsx",
      );
      setStatus("Downloaded revision " + book.revision);
      collapse(submit.current);
    } catch (error) {
      if (pending.current === job)
        setStatus(
          job.signal.aborted
            ? "Export cancelled"
            : error instanceof Error
              ? error.message
              : "Export failed",
        );
    } finally {
      if (pending.current === job) {
        pending.current = null;
        setWritingTab(undefined);
      }
    }
  }
  return (
    // A held Space activates a button on keyup. Never let a button pressed
    // in the previous session download a different file on release.
    <div key={session.importId} className="downloads" data-export-ms={exportMs}>
      <WorkbookSource session={session} onLocate={onLocate} />
      {hidden && (
        <div role="status" aria-atomic="true">
          {remaining} hidden in this session. The original download keeps the
          saved visibility.
          {visibility &&
            remaining > 0 &&
            !availability?.hidden &&
            " No other sheets can be shown here."}
        </div>
      )}
      {visibility && (
        <button
          type="button"
          aria-haspopup="dialog"
          // A native disabled button would lose the focus returned by the
          // picker after the final sheet. Guard activation in choose as well.
          aria-disabled={!canShow}
          onClick={(event) => void choose(event.currentTarget)}
        >
          {visibility.show.label}
        </button>
      )}
      <button onClick={() => save(session.original, "original.xlsx")}>
        Download original
      </button>
      {session.preserve && !hidden && (
        <EditedCopy session={session} onLocate={onLocate} />
      )}
      <button
        ref={opener}
        disabled={busy || dirty || blocked}
        aria-expanded={dialect !== undefined}
        onClick={() => {
          setDialect(dialect ? undefined : "transitional");
          setStatus("");
          setExportMs(undefined);
        }}
      >
        Download data-only copy
      </button>
      {dirty && !session.preserve && (
        <span>Apply or discard the draft first.</span>
      )}
      {dialect && !blocked && (
        <>
          <fieldset className="file-choice" disabled={busy}>
            <legend>Copy format</legend>
            {(["transitional", "strict"] as const).map((target) => (
              <label key={target}>
                <input
                  type="radio"
                  name={radioGroup}
                  value={target}
                  checked={dialect === target}
                  disabled={busy}
                  onChange={() => setDialect(target)}
                />
                {target === "strict" ? "Strict" : "Transitional"}
              </label>
            ))}
          </fieldset>
          <div className="copy-loss">
            <p>
              The copy opens on <bdi>{writingTab ?? tab()}</bdi>.
            </p>
            {includeSheetDimensions && (
              <p>
                This copy rebuilds saved ranges from exported cells where
                possible.
              </p>
            )}
            <strong aria-live="polite">
              {dialect === session.dialect
                ? dialect === "strict"
                  ? "Creates a Strict file."
                  : "Creates a Transitional file."
                : dialect === "strict"
                  ? "Converts Transitional to Strict."
                  : "Converts Strict to Transitional."}
            </strong>
            <p>
              Styles, drawings, row heights and document metadata such as
              revision IDs and file locations are omitted. Dates appear as
              serial numbers.
            </p>
            <p>
              The copy keeps values, simple arithmetic and local SUM formulas
              over one range. Cached results are removed.
            </p>
          </div>
          <button
            ref={submit}
            disabled={!busy && (dirty || blocked)}
            onClick={busy ? () => pending.current?.abort() : write}
          >
            {busy ? "Cancel export" : "Confirm download"}
          </button>
          {!busy && (
            <button onClick={(event) => collapse(event.currentTarget)}>
              Keep editing
            </button>
          )}
        </>
      )}
      {status && <span role="status">{status}</span>}
      {exportMs !== undefined && (
        <span>{exportMs.toFixed(1)} ms to export</span>
      )}
    </div>
  );
}

function ExpressionInfo({
  info,
}: {
  info: ReturnType<typeof inspectExpression>;
}) {
  if (info.kind === "literal")
    return typeof info.value === "string" && info.value.startsWith("=") ? (
      <p data-expression>Literal text · {info.value}</p>
    ) : null;
  const { source, references, problem } = info.expression;
  return (
    <div data-expression>
      <h3>Formula source</h3>
      <code>={source}</code>
      <p>
        Cache · {info.cache}
        {info.cached !== undefined ? " · " + JSON.stringify(info.cached) : ""}
      </p>
      <p>Parser · {problem ?? "parsed"}</p>
      {references.length > 0 && (
        <details>
          <summary>Reference occurrences · {references.length}</summary>
          {references.map((r) => (
            <p key={r.start}>
              {source.slice(r.start, r.end)} · [{r.start}, {r.end})
            </p>
          ))}
        </details>
      )}
      <p>
        Full workbook save is unavailable. Download the original to preserve its
        contents.
      </p>
    </div>
  );
}
