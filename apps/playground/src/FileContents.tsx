import {
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { createPortal } from "react-dom";
import {
  ArrowDownLeft,
  ArrowUpRight,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  FileSearch,
  Search,
  X,
} from "lucide-react";
import { createInspector, labels, type Inspector } from "./inspection";
import { originalHiddenCount, type ImportedSession } from "./local-xlsx";
import type { inspectXlsx } from "@dattum/xlsx/inspect";
import "./file-contents.css";

type SessionProps = { session: ImportedSession; inspect: typeof inspectXlsx };

/** Use a separate modal for the optional file inventory. Returning from it
 * leaves the editing session, draft and original download unchanged. */
export function InspectFile({ session, inspect }: SessionProps) {
  // A file can be replaced while inspection is open, including by another
  // with the same name. The toggle must never retain the previous buffer.
  const visit = useMemo(() => Symbol(session.name), [session]);
  const [active, setActive] = useState<symbol>();
  return (
    <>
      <button
        className="inspect-file"
        type="button"
        onClick={() => setActive(visit)}
      >
        <FileSearch size={16} aria-hidden="true" />
        Inspect file
      </button>
      {active === visit &&
        createPortal(
          <FileContents
            session={session}
            inspect={inspect}
            close={() => setActive(undefined)}
          />,
          document.body,
        )}
    </>
  );
}

function FileContents({
  session,
  inspect,
  close,
}: SessionProps & { close: () => void }) {
  const ref = useRef<HTMLDialogElement>(null);
  const model = useMemo(
    () =>
      createInspector({
        inspect,
        original: session.original,
        observedParts: session.observedParts,
      }),
    [session, inspect],
  );
  const view = useSyncExternalStore(model.subscribe, model.view);
  useLayoutEffect(() => {
    const dialog = ref.current!;
    if (!dialog.open) dialog.showModal();
    void model.start();
    return model.stop;
  }, [model]);
  const closeDialog = () => ref.current?.close();
  const { report, selected } = view;
  return (
    <dialog
      className="file-contents"
      ref={ref}
      aria-label="File contents"
      onClose={(event) => {
        // A portal keeps its React parent. Avoid closing the import report
        // underneath this dialog when Escape dismisses the part browser.
        event.stopPropagation();
        close();
      }}
    >
      <header>
        <div>
          <h2>File contents</h2>
          <bdi>{session.name}</bdi>
        </div>
        <button
          type="button"
          aria-label="Close file contents"
          onClick={closeDialog}
        >
          <X size={20} aria-hidden="true" />
        </button>
      </header>
      {view.status === "loading" && (
        <div className="parts-notice">
          <span role="status">Reading file contents…</span>
          <button onClick={closeDialog}>Cancel inspection</button>
        </div>
      )}
      {view.status === "failed" && (
        <div className="parts-notice">
          <span role="alert">
            Couldn’t read the file contents. Your worksheet is still open.
          </span>
          <button onClick={() => void model.start()}>Try again</button>
        </div>
      )}
      {report && (
        <>
          <div
            className="parts-summary"
            data-inspect-ms={report.inspectMs}
            data-inspect-status={report.status}
            data-inspect-delivery-ms={report.deliveryMs}
          >
            <span>
              {report.parts.length} parts · {report.linkCount} connections
            </span>
            {view.storage && <span>{view.storage}</span>}
            <details>
              <summary>File SHA-256</summary>
              <code>{report.sourceSha256}</code>
            </details>
          </div>
          {report.issue && (
            <p role="alert">Partial inventory. {report.issue.error}</p>
          )}
          {report.hasSignature && (
            <p>Signature markers found. Save the original to keep them.</p>
          )}
          {originalHiddenCount(session.workbook) > 0 ? (
            <p>
              Part names and connections are omitted because they can identify
              hidden worksheets.
            </p>
          ) : (
            <div className="parts-body">
              <section aria-label="Browse parts">
                <div className="parts-tools">
                  <label>
                    <Search size={16} aria-hidden="true" />
                    <input
                      type="search"
                      aria-label="Find a part"
                      placeholder="Find a part"
                      value={view.search}
                      onChange={(event) => model.search(event.target.value)}
                      onKeyDown={(event) => {
                        if (event.key === "Escape") {
                          event.preventDefault();
                          closeDialog();
                        }
                      }}
                    />
                  </label>
                  <label>
                    <select
                      aria-label="Show parts"
                      value={view.filter}
                      onChange={(event) =>
                        model.filter(event.target.value as keyof typeof labels)
                      }
                    >
                      {Object.entries(labels)
                        .filter(
                          ([id]) =>
                            id === "all" ||
                            (report.status === "indexed"
                              ? id !== "unknown"
                              : id === "unknown"),
                        )
                        .map(([id, name]) => (
                          <option key={id} value={id}>
                            {name}
                          </option>
                        ))}
                    </select>
                    <ChevronDown size={16} aria-hidden="true" />
                  </label>
                </div>
                <PartList model={model} />
                <Pages
                  title="parts"
                  page={view.items}
                  offset={view.offset}
                  total={view.total}
                  move={model.page}
                />
              </section>
              {selected && <PartDetails model={model} />}
            </div>
          )}
        </>
      )}
    </dialog>
  );
}

function PartList({ model }: { model: Inspector }) {
  const { items, selected, offset } = model.view();
  const list = useRef<HTMLUListElement>(null);
  useLayoutEffect(() => {
    const el = list.current?.querySelector<HTMLButtonElement>(
      "[aria-current=true]",
    );
    if (el) el.scrollIntoView({ block: "nearest" });
  }, [selected, offset]);
  return items.length === 0 ? (
    <p role="status">No matching parts</p>
  ) : (
    <ul ref={list} aria-label="File parts">
      {items.map((item) => (
        <li key={item.index}>
          <button
            aria-current={selected === item}
            onClick={() => model.choose(item.index)}
          >
            <bdi>{item.name}</bdi>
            <small>{labels[item.disposition]}</small>
          </button>
        </li>
      ))}
    </ul>
  );
}
function Pages({
  title,
  page,
  offset,
  total,
  move,
}: {
  title: string;
  page: readonly unknown[];
  offset: number;
  total: number;
  move: (step: 1 | -1) => void;
}) {
  const bar = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    // Returning from a short last page grows the list above the controls.
    // Keep keyboard focus visible even when the new position is off screen.
    if (bar.current?.contains(document.activeElement))
      bar.current.scrollIntoView({ block: "nearest" });
  }, [offset]);
  if (offset === 0 && page.length === total) return null;
  return (
    <div ref={bar} className="parts-pages">
      <button
        aria-label={"Previous " + title}
        onClick={() => move(-1)}
        aria-disabled={offset === 0}
      >
        <ChevronLeft size={17} aria-hidden="true" />
      </button>
      <span aria-live="polite">
        {offset + 1}–{offset + page.length} of {total}
      </span>
      <button
        aria-label={"Next " + title}
        onClick={() => move(1)}
        aria-disabled={offset + page.length >= total}
      >
        <ChevronRight size={17} aria-hidden="true" />
      </button>
    </div>
  );
}
function PartDetails({ model }: { model: Inspector }) {
  const { selected: part, report } = model.view();
  const heading = useRef<HTMLHeadingElement>(null);
  const navigated = useRef(false);
  function follow(target: Parameters<Inspector["follow"]>[0]) {
    navigated.current = true;
    model.follow(target);
  }
  useLayoutEffect(() => {
    // Following an edge can remove the focused button. Direct list
    // selections keep their own focus so arrow and tab navigation work.
    if (navigated.current) heading.current?.focus();
    navigated.current = false;
  });
  if (!part || !report) return null;
  return (
    <section className="part-info" key={part.index} aria-label="Part details">
      <h3 tabIndex={-1} ref={heading}>
        <bdi>{part.name}</bdi>
      </h3>
      <p>
        {labels[part.disposition]} · {part.role} · part {part.index + 1}
      </p>
      <dl>
        <dt>Size</dt>
        <dd>
          {part.bytes.toLocaleString("en-US")} bytes ·{" "}
          {part.compressedBytes.toLocaleString("en-US")} compressed
        </dd>
        {part.mediaType && (
          <>
            <dt>Type</dt>
            <dd>{part.mediaType}</dd>
          </>
        )}
        {part.owner !== null && (
          <>
            <dt>Owner</dt>
            <dd>
              {part.owner === "package" ? (
                "Package"
              ) : (
                <button onClick={() => follow(part.owner!)}>
                  <bdi>{report.parts[part.owner].name}</bdi>
                </button>
              )}
            </dd>
          </>
        )}
        <dt>SHA-256</dt>
        <dd>
          <code>{part.sha256}</code>
        </dd>
      </dl>
      <Connections model={model} follow={follow} direction="incoming" />
      <Connections model={model} follow={follow} direction="outgoing" />
    </section>
  );
}
function Connections({
  model,
  follow,
  direction,
}: {
  model: Inspector;
  follow: Inspector["follow"];
  direction: "incoming" | "outgoing";
}) {
  const view = model.view(),
    group = view[direction];
  if (!group || !view.report || group.total === 0) return null;
  const incoming = direction === "incoming";
  const Arrow = incoming ? ArrowDownLeft : ArrowUpRight;
  const parts = view.report.parts;
  return (
    <div className="part-links">
      <h4>
        <Arrow size={16} aria-hidden="true" />
        {incoming ? "Incoming" : "Outgoing"} · {group.total}
      </h4>
      {group.rows.map((link) => {
        const ref = incoming ? link.owner : link.target;
        const label =
          ref === "package"
            ? "Package"
            : ref === "external"
              ? ""
              : parts[ref].name;
        return (
          <div key={link.owner + "/" + link.id}>
            {ref === "external" ? (
              <span>External hyperlink omitted</span>
            ) : (
              <button aria-label={"Go to " + label} onClick={() => follow(ref)}>
                <bdi>{label}</bdi>
              </button>
            )}
            <small>
              <bdi>{link.id}</bdi> · {link.kind}
            </small>
          </div>
        );
      })}
      <Pages
        title={direction + " connections"}
        page={group.rows}
        offset={group.offset}
        total={group.total}
        move={(step) => model.connections(direction, step)}
      />
    </div>
  );
}
