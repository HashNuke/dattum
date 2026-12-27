import {
  createWorkbookEditor,
  createWorkbookPresenter,
  type WorkbookPresenter,
  type WorksheetChangeSource,
} from "@dattam/core";
import type { XlsxImport } from "@dattam/xlsx";

/** Lazy codec boundary shared by the standalone example and the worksheet. */
export type Codec = Pick<
  typeof import("@dattam/xlsx"),
  "inputLimit" | "importXlsx" | "exportXlsx"
> & { inspectXlsx?: typeof import("@dattam/xlsx/inspect").inspectXlsx };
export type SheetSession = {
  started: number;
  firstGridMs?: number;
  name: string;
  presenter: WorkbookPresenter;
  scroll: Map<string, [number, number]>;
};
export type ImportedSession = SheetSession &
  XlsxImport & {
    original: ArrayBuffer;
    source: WorksheetChangeSource;
    write: Codec["exportXlsx"];
    inspect?: Codec["inspectXlsx"];
  };

/** Stop waiting for the module, browser read or decoder on cancellation.
 * The underlying module load and file read cannot be stopped. Observe both
 * outcomes even after abort, so a late rejection never escapes the caller.
 * Only use for results that do not need explicit disposal.
 */
export function untilCancelled<T>(
  signal: AbortSignal,
  start: () => Promise<T>,
) {
  signal.throwIfAborted();
  let cancel: () => void;
  return new Promise<T>((resolve, reject) => {
    cancel = () => reject(signal.reason);
    signal.addEventListener("abort", cancel, { once: true });
    start().then(resolve, reject);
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
  if (file.size > codec.inputLimit)
    throw Error("Choose an XLSX file up to 32 MiB.");
  const original = await untilCancelled(signal, () => file.arrayBuffer());
  signal.throwIfAborted();
  opening();
  const result = await untilCancelled(signal, () =>
    codec.importXlsx(original, { signal }),
  );
  signal.throwIfAborted();
  const editor = createWorkbookEditor(result.workbook);
  return {
    ...result,
    started,
    original,
    write: codec.exportXlsx,
    inspect: codec.inspectXlsx,
    name: file.name,
    // Imported cells have typed scalar editing only. Do not grant direct
    // formula entry, automatic calculation or a newly authored export.
    presenter: createWorkbookPresenter(editor),
    source: Object.freeze({
      getWorkbook: editor.getWorkbook,
      getChangeRevision: editor.getChangeRevision,
      subscribeChanges: editor.subscribeChanges,
    }),
    scroll: new Map(),
  };
}
