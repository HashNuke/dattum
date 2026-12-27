import {
  createWorkbookEditor,
  createWorkbookPresenter,
  visibleSheets,
  type Workbook,
  type WorkbookPresenter,
  type WorksheetChangeSource,
} from "@dattum/core";
import type { XlsxError, XlsxImport } from "@dattum/xlsx";

/** Lazy codec boundary shared by the standalone example and the worksheet. */
export type Codec = Pick<
  typeof import("@dattum/xlsx"),
  "inputLimit" | "importXlsx" | "exportXlsx"
> & {
  inspectXlsx?: typeof import("@dattum/xlsx/inspect").inspectXlsx;
  preparePreservedXlsx?: typeof import("@dattum/xlsx/preserve").preparePreservedXlsx;
};
export type SheetSession = {
  started: number;
  firstGridMs?: number;
  name: string;
  presenter: WorkbookPresenter;
  scroll: Map<string, [number, number]>;
};
let nextImportId = 0;
export type ImportedSession = SheetSession &
  XlsxImport & {
    /** Distinguish two successful opens, including the same name and bytes. */
    readonly importId: number;
    /** A separate grant issued only to the client that opened this exact file. */
    visibility?: ReturnType<
      typeof import("@dattum/xlsx").createRestorableXlsx
    >["visibility"];
    original: ArrayBuffer;
    source: WorksheetChangeSource;
    write: Codec["exportXlsx"];
    inspect?: Codec["inspectXlsx"];
    preserve?: Codec["preparePreservedXlsx"];
    /** Invalidate an approval even when a draft was immediately dismissed. */
    getDraftRevision: () => number;
  };

/** Show counts from the original file even after the host has restored
 * a snapshot with different visible tabs. Older loaders have only a roster. */
export function originalHiddenCount(book: Workbook) {
  const counts = book.sourceHiddenSheets;
  return counts
    ? counts.hidden + counts.veryHidden
    : book.sheets.length - visibleSheets(book).length;
}

/** Check both snapshots independently of the warning array. An all-visible
 * copy can still originate in a file with hidden data. */
export function hiddenCopyRisk(session: ImportedSession, live: Workbook) {
  return (
    originalHiddenCount(session.workbook) > 0 ||
    (live !== session.workbook && originalHiddenCount(live) > 0)
  );
}

/** A data-only file gets fresh ranges if the original saved any. Never
 * inspect a blocked workbook's declarations to populate a copy preview. */
export function dataOnlyPlan(session: ImportedSession, live: Workbook) {
  const hidden = hiddenCopyRisk(session, live);
  const blocked = hidden || !!session.blocked.length;
  const includeSheetDimensions =
    !blocked &&
    !!session.sheetDimensions?.some(
      ({ declaration }) => declaration.status !== "absent",
    );
  return { hidden, blocked, includeSheetDimensions };
}

const messages = {
  load: "Could not load XLSX support. Reload to retry.",
  size: "Choose an XLSX file up to 32 MiB.",
  read: "Could not read the local file. Select it again.",
  open: "Could not open this workbook. Try another XLSX file.",
  cancelled: "Import cancelled.",
  invalid: "Choose a valid XLSX file.",
  corrupt: "Could not read this XLSX file. Try a fresh copy.",
  conflict:
    "This workbook contains conflicting file information. Try a newly saved copy.",
  protected: "Choose an unprotected XLSX copy.",
  unsupported:
    "Dattum does not support a feature in this workbook. Try a simplified XLSX copy.",
  limit:
    "This workbook exceeds the local import limits. Try a smaller workbook.",
  timeout:
    "Opening the workbook timed out. Try again or choose a smaller file.",
  worker: "The XLSX worker could not finish. Retry opening the file.",
} satisfies Record<
  XlsxError["code"] | "load" | "size" | "read" | "open",
  string
>;

class LocalIssue extends Error {
  constructor(readonly code: "size" | "read" | "load" | "open") {
    super(messages[code]);
  }
}

/** Translate a browser or worker failure without loading the codec at startup.
 * Never report raw decoder details or infer that the original file is damaged. */
export function fileProblem(error: unknown) {
  // Decoders can come from the embedding host. Ignore getters and retain
  // a generic fallback when the error does not expose plain diagnostics.
  try {
    if (error instanceof Error) {
      const hint: unknown = Object.getOwnPropertyDescriptor(
        error,
        "code",
      )?.value;
      if (typeof hint === "string" && Object.hasOwn(messages, hint)) {
        const code = hint as keyof typeof messages;
        if (
          code === "conflict" &&
          Object.getOwnPropertyDescriptor(error, "message")?.value ===
            "Workbook conformance disagrees with its dialect"
        )
          return {
            code,
            message:
              "The declared XLSX format conflicts with the file. Try a new Strict or Transitional copy.",
          };
        return { code, message: messages[code] };
      }
    }
  } catch {
    // Even reading the descriptor of an error supplied by a host can fail.
  }
  return { code: "open" as const, message: messages.open };
}

/** Stop waiting for the module, browser read or decoder on cancellation.
 * The underlying module load and file read cannot be stopped. Observe both
 * outcomes even after abort, so a late rejection never escapes the caller.
 * Only use for results that do not need explicit disposal.
 */
export function untilCancelled<T>(
  signal: AbortSignal,
  start: () => Promise<T>,
  failure?: "load" | "read",
) {
  signal.throwIfAborted();
  let cancel: () => void;
  return new Promise<T>((resolve, reject) => {
    cancel = () => reject(signal.reason);
    signal.addEventListener("abort", cancel, { once: true });
    const fail = (error: unknown) =>
      reject(failure ? new LocalIssue(failure) : error);
    try {
      start().then(resolve, fail);
    } catch (error) {
      fail(error);
    }
  }).finally(() => signal.removeEventListener("abort", cancel));
}

/** Read the user's local file once. Retain the exact source even after edits.
 * File.arrayBuffer cannot be interrupted. Drop its result on cancellation.
 * The caller owns a returned session and must dispose its presenter on close.
 */
export async function readLocalXlsx(
  file: File,
  codec: Codec,
  signal: AbortSignal,
  opening: () => void,
): Promise<ImportedSession> {
  const started = performance.now();
  signal.throwIfAborted();
  if (file.size > codec.inputLimit) throw new LocalIssue("size");
  const original = await untilCancelled(
    signal,
    () => file.arrayBuffer(),
    "read",
  );
  signal.throwIfAborted();
  opening();
  const reader = codec.importXlsx;
  const result = await untilCancelled(signal, () =>
    reader.call(codec, original, { signal, includeHiddenSheets: true }),
  );
  signal.throwIfAborted();
  // Project only declared data. Spreading a third-party result could run
  // an unrelated action getter or consume another import's one-use grant.
  const {
    workbook: imported,
    activeSheetId: openingId,
    sheetDimensions,
    openingIssue,
    compatibility,
    pivot,
  } = result;
  const details = {
    dialect: result.dialect,
    declaration: result.declaration,
    edition: result.edition,
    observedParts: result.observedParts,
    warnings: result.warnings,
    blocked: result.blocked,
    decodeMs: result.decodeMs,
    deliveryMs: result.deliveryMs,
    ...(openingId !== undefined && { activeSheetId: openingId }),
    ...(sheetDimensions !== undefined && { sheetDimensions }),
    ...(openingIssue !== undefined && { openingIssue }),
    ...(compatibility !== undefined && { compatibility }),
    ...(pivot !== undefined && { pivot }),
  };
  // Check the reader we actually called. A custom loader may return a copy
  // or replay an unused import from another file. Only the native client can
  // redeem its immutable response. Keep ordinary viewing available otherwise.
  let restoration;
  if (imported.sourceHiddenSheets?.hidden) {
    const client = await untilCancelled(signal, () => import("@dattum/xlsx"));
    signal.throwIfAborted();
    if (reader === client.importXlsx)
      restoration = client.createRestorableXlsx(result);
  }
  const editor = restoration?.editor ?? createWorkbookEditor(imported);
  const workbook = editor.getWorkbook();
  if (
    openingId !== undefined &&
    !visibleSheets(workbook).some((s) => s.id === openingId)
  )
    throw new LocalIssue("open");
  // Imported cells have typed scalar editing only. Do not grant direct
  // formula entry, automatic calculation or a newly authored export.
  const presenter = createWorkbookPresenter(editor);
  // Resolve the opening view before publication. No observer should see a
  // transient first tab or replay this selection on a later activation.
  if (openingId !== undefined) presenter.activate(openingId);
  // Register before publishing the session. A later listener can cancel a
  // draft synchronously, before other subscribers see its initial snapshot.
  // Presenter disposal clears this session's observation with the others.
  let drafts = 0;
  presenter.subscribe(() => {
    if (presenter.getSnapshot().mode !== "navigate") drafts++;
  });
  return {
    ...details,
    ...(restoration && { visibility: restoration.visibility }),
    importId: ++nextImportId,
    workbook,
    started,
    original,
    write: codec.exportXlsx,
    inspect: codec.inspectXlsx,
    preserve: codec.preparePreservedXlsx,
    name: file.name,
    presenter,
    getDraftRevision: () => drafts,
    source: Object.freeze({
      getWorkbook: editor.getWorkbook,
      getChangeRevision: editor.getChangeRevision,
      subscribeChanges: editor.subscribeChanges,
    }),
    scroll: new Map(),
  };
}
