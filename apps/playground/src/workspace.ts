import {
  readLocalXlsx,
  fileProblem,
  untilCancelled,
  type Codec,
  type ImportedSession,
} from "./local-xlsx";
import {
  createAuthoredWorkbook,
  createDeadlines,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetChanges,
  registerCopyPolicy,
  type StoredValue,
  type Workbook,
  type WorkbookPresenter,
} from "@dattum/core";

function cells(rows: (StoredValue | undefined)[][]) {
  return rows.flatMap((values, row) =>
    values.flatMap((value, column) =>
      value === undefined ? [] : [{ row, column, value }],
    ),
  );
}

/** Seed the data and styles in revision zero. Loading a sample is never an undo step. */
function starter() {
  const orders = [
    ["East", "Tea", 2, 4.5],
    ["East", "Coffee", 1, 6],
    ["West", "Tea", 3, 4.5],
    ["West", "Coffee", 2, 6],
    ["North", "Tea", 4, 4.5],
    ["North", "Coffee", 2, 6],
    ["East", "Cocoa", 3, 3],
    ["West", "Juice", 3, 3.5],
  ];
  const headings = { bold: true, color: "#FFFFFF", fill: "#25549F" };
  return createWorkbook(
    [
      {
        id: "sales",
        name: "Sales",
        cells: cells([
          [
            "Region",
            "Product",
            "Units",
            "Unit price",
            "Amount",
            "Tax rate",
            "With tax",
          ],
          ...orders.map((order, i) => [
            ...order,
            { formula: "C" + (i + 2) + "*D" + (i + 2) },
            [0.125, 0.1, 0.075, 0.05][i % 4],
            { formula: "E" + (i + 2) + "+E" + (i + 2) + "*F" + (i + 2) },
          ]),
          [
            "Total",
            undefined,
            undefined,
            undefined,
            { formula: "SUM(E2:E" + (orders.length + 1) + ")" },
            undefined,
            { formula: "SUM(G2:G" + (orders.length + 1) + ")" },
          ],
        ]),
      },
      {
        id: "inventory",
        name: "Inventory",
        cells: cells([
          ["Product", "Stock", "Reserved", "Available", "Reorder at"],
          ...[
            ["Tea", 24, 4, 10],
            ["Coffee", 16, 1, 8],
            ["Cocoa", 8, 5, 5],
            ["Juice", 32, 7, 10],
          ].map(([product, stock, reserved, reorder], i) => [
            product,
            stock,
            reserved,
            { formula: "B" + (i + 2) + "-C" + (i + 2) },
            reorder,
          ]),
        ]),
      },
    ],
    1900,
    [
      ...["sales", "inventory"].map((sheetId) => ({
        sheetId,
        row: 0,
        column: 0,
        rows: 1,
        columns: sheetId === "sales" ? 7 : 5,
        appearance: headings,
      })),
      {
        sheetId: "sales",
        row: 1,
        column: 3,
        rows: 9,
        columns: 2,
        code: '"$"#,##0.00',
      },
      {
        sheetId: "sales",
        row: 0,
        column: 5,
        rows: 1048576,
        columns: 1,
        code: "0.0%",
      },
      {
        sheetId: "sales",
        row: 1,
        column: 6,
        rows: 9,
        columns: 1,
        code: '"$"#,##0.00',
      },
      {
        sheetId: "sales",
        row: 9,
        column: 0,
        rows: 1,
        columns: 4,
        appearance: { bold: true, fill: "#E4EEFF", color: "#143975" },
      },
      {
        sheetId: "sales",
        row: 9,
        column: 4,
        rows: 1,
        columns: 3,
        appearance: {
          bold: true,
          fill: "#E4EEFF",
          color: "#143975",
          align: "right",
        },
      },
      {
        sheetId: "sales",
        row: 1,
        column: 2,
        rows: 8,
        columns: 5,
        appearance: { align: "right" },
      },
      {
        sheetId: "inventory",
        row: 1,
        column: 1,
        rows: 4,
        columns: 4,
        appearance: { align: "right" },
      },
    ],
  );
}

function authored(id: number, name: string, book: Workbook) {
  const { editor, entry, sheets, visibility } = createAuthoredWorkbook({
    source: "new",
    workbook: book,
    formulas: true,
    sheets: true,
    visibility: true,
  });
  const presenter = createWorkbookPresenter(editor, {
    entry,
  });
  // Watch before exposing the presenter. A later listener may immediately
  // cancel a draft or return to the same tab inside a nested publication.
  let tab = presenter.getSnapshot().sheetId;
  let inputVersion = 0,
    tabVersion = 0;
  const stop = presenter.subscribe(() => {
    const { mode, sheetId } = presenter.getSnapshot();
    if (mode !== "navigate") inputVersion++;
    if (sheetId !== tab) {
      tab = sheetId;
      tabVersion++;
    }
  });
  const changes = createWorksheetChanges(editor, presenter);
  const release = registerCopyPolicy(presenter, () => true);
  const deadlines = createDeadlines<symbol>();
  return {
    id,
    name,
    origin: "authored" as const,
    get inputVersion() {
      return inputVersion;
    },
    get tabVersion() {
      return tabVersion;
    },
    deadlines,
    sheets,
    visibility,
    changes,
    editor,
    presenter,
    dispose() {
      stop();
      deadlines.dispose();
      changes.dispose();
      release();
      presenter.dispose();
    },
  };
}
export type AuthoredDocument = ReturnType<typeof authored>;
function imported(id: number, name: string, session: ImportedSession) {
  const { presenter } = session;
  const changes = createWorksheetChanges(session.source, presenter);
  return {
    id,
    name,
    origin: "imported" as const,
    presenter,
    session,
    changes,
    dispose() {
      changes.dispose();
      presenter.dispose();
    },
  };
}
export type ImportedDocument = ReturnType<typeof imported>;
export type WorkspaceDocument = AuthoredDocument | ImportedDocument;
export type FileNotice = Readonly<
  {
    message: string;
  } & (
    | { kind: "busy" | "cancelled" }
    | ({ kind: "error" } & ReturnType<typeof fileProblem>)
    | { kind: "ready"; id: number; held: boolean }
  )
>;
type Selection = ReturnType<WorkbookPresenter["getSnapshot"]>;

/** Keep active views alive while the SPA visits a guide. Only close or final teardown disposes them. */
export function createWorkspace(
  load: () => Promise<Codec> = () => import("./workbook-codec.js"),
) {
  const sample = authored(0, "Sales workbook", starter());
  sample.presenter.select({ row: 1, column: 2 });
  const documents = new Map<number, WorkspaceDocument>([[sample.id, sample]]);
  const holds = new WeakMap<WorkspaceDocument, Set<symbol>>();
  let pending: AbortController | undefined;
  const list = () => Object.freeze([...documents.values()]);
  let openDocuments = list();
  const listeners = new Set<() => void>();
  let next = 1,
    closed = false;
  function snapshot(active: WorkspaceDocument, notice?: FileNotice) {
    return Object.freeze({
      active,
      documents: openDocuments,
      notice,
    });
  }
  const initial = snapshot(sample);
  let state = initial;
  let activation = 0;
  function publish(active: WorkspaceDocument, notice?: FileNotice) {
    // Capture every document switch before listeners can switch back.
    if (active !== state.active) activation++;
    state = snapshot(active, notice);
    for (const fn of listeners) fn();
  }
  function check() {
    if (closed) throw Error("Workspace closed");
  }
  // Abort dispatches synchronously. A callback may start a replacement
  // open, switch documents or dispose the store. Its intent takes priority.
  function abort() {
    const before = state;
    const job = pending;
    pending = undefined;
    job?.abort();
    return !closed && !pending && state === before;
  }
  function cancelled() {
    publish(state.active, {
      kind: "cancelled",
      message: "Import cancelled.",
    });
  }
  function uniqueName(file: string) {
    const used = new Set(openDocuments.map((doc) => doc.name));
    let name = file;
    for (let i = 2; used.has(name); i++) name = file + " (" + i + ")";
    return name;
  }
  function reflectHold(doc: WorkspaceDocument) {
    const { notice, active } = state;
    if (!closed && active === doc && notice?.kind === "ready") {
      const held = holds.has(doc);
      if (held !== notice.held) publish(active, { ...notice, held });
    }
  }
  return {
    getSnapshot: () => state,
    get activation() {
      return activation;
    },
    /** Secondary views can own drafts outside the sheet presenter. Keep
     * those views mounted until the user can explicitly switch documents. */
    holdActivation(doc: WorkspaceDocument) {
      check();
      const token = Symbol(),
        locks = holds.get(doc) ?? new Set<symbol>();
      locks.add(token);
      holds.set(doc, locks);
      const release = () => {
        if (!locks.delete(token)) return;
        if (!locks.size) holds.delete(doc);
        reflectHold(doc);
      };
      try {
        reflectHold(doc);
        return release;
      } catch (error) {
        // A failed subscriber must not leave the caller without the ability
        // to release the hold. publish updates state before callbacks.
        try {
          release();
        } catch {
          /* Preserve the original subscriber error. */
        }
        throw error;
      }
    },
    /** Decode in a worker. A newer picker result or a document switch
     * invalidates this request. A dismissed picker never calls this method. */
    async openXlsx(file: File) {
      check();
      if (!abort()) return;
      const job = (pending = new AbortController()),
        source = state.active;
      const current = () =>
        !closed && pending === job && state.active === source;
      const busy = (message: string) =>
        publish(source, { kind: "busy", message });
      let session: ImportedSession | undefined;
      let doc: ImportedDocument;
      try {
        busy("Reading file…");
        if (!current()) return;
        const codec = await untilCancelled(job.signal, load, "load");
        if (!current()) return;
        session = await readLocalXlsx(file, codec, job.signal, () =>
          busy("Opening workbook…"),
        );
        if (!current()) {
          session.presenter.dispose();
          return;
        }
        doc = imported(next, uniqueName(session.name), session);
      } catch (error) {
        session?.presenter.dispose();
        if (!current()) return;
        const problem = fileProblem(error);
        if (!current()) return;
        pending = undefined;
        if (problem.code === "cancelled") cancelled();
        else publish(source, { kind: "error", ...problem });
        return;
      }
      if (!current()) {
        doc.dispose();
        return;
      }
      pending = undefined;
      next++;
      documents.set(doc.id, doc);
      openDocuments = list();
      // Keep the native textarea and IME context intact if the user started
      // typing before the worker replied. The result remains in File.
      if (
        !holds.has(source) &&
        source.presenter.getSnapshot().mode === "navigate"
      )
        publish(doc);
      else
        publish(source, {
          kind: "ready",
          held: holds.has(source),
          message: doc.name + " is ready.",
          id: doc.id,
        });
    },
    cancelOpen() {
      check();
      if (!pending) return;
      if (!abort()) return;
      cancelled();
    },
    dismissNotice() {
      check();
      if (!pending && state.notice) publish(state.active);
    },
    subscribe(fn: () => void) {
      check();
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    newBlank() {
      check();
      if (!abort()) return;
      const id = next++;
      const doc = authored(
        id,
        uniqueName("Book " + id),
        createWorkbook([{ id: "first", name: "Sheet 1" }]),
      );
      documents.set(id, doc);
      openDocuments = list();
      publish(doc);
    },
    switchTo(id: number) {
      check();
      const doc = documents.get(id);
      if (!doc) throw Error("Unknown workbook");
      if (state.active !== doc) {
        if (!abort()) return;
        publish(doc);
      }
    },
    close(id: number, expected: Selection) {
      check();
      const current = state.active;
      if (id !== current.id || current.presenter.getSnapshot() !== expected)
        throw Error("Workbook changed");
      if (current === sample) throw Error("Keep the starter workbook open");
      if (!abort()) return;
      // The import's abort callback may have edited this same presenter
      // without changing the workspace. Its old close approval is stale.
      if (current.presenter.getSnapshot() !== expected) {
        cancelled();
        throw Error("Workbook changed");
      }
      documents.delete(id);
      openDocuments = list();
      try {
        publish(sample);
      } finally {
        current.dispose();
      }
    },
    dispose() {
      closed = true;
      abort();
      listeners.clear();
      for (const doc of documents.values()) doc.dispose();
      documents.clear();
      // A host can retain this closed store. Neither snapshot cache should
      // retain an imported file, its source bytes or the per-view dimensions.
      openDocuments = initial.documents;
      state = initial;
    },
  };
}
export type Workspace = ReturnType<typeof createWorkspace>;
