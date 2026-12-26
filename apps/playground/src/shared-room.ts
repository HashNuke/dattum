import { correction, salesReport } from "./shared-report";
export const guestActor = (session: string) => ({
  participant: "Guest",
  session,
});
import {
  connectPresence,
  createReplica,
  createWorkbookAuthority,
  readStoredCell,
  type EditReceipt,
  type PresenceMessage,
  type SharedEdit,
  type Workbook,
} from "@dattam/core";
import { salesTable } from "./sales-table";
export const room = {
  version: 1,
  document: "sales",
  epoch: "local",
  engine: "dattam-1",
} as const;
export const units = (row: number) => ({ sheetId: "sales", row, column: 2 });
export function salesBook() {
  const sales = salesTable();
  try {
    return sales.editor.getWorkbook();
  } finally {
    sales.dispose();
  }
}
export const amount = (book: Workbook, row: number) =>
  Number(readStoredCell(book.sheets[0], units(row)));
export function sharedRoom() {
  let allowed = true,
    policyVersion = 0,
    notice = "",
    review: ReturnType<typeof correction> | undefined;
  let blocked = false,
    guest: Window | null = null,
    session = "";
  const authority = createWorkbookAuthority(
    room,
    salesBook(),
    (actor, edit) =>
      !(blocked && actor.participant === "Guest") &&
      (actor.participant !== "Sales assistant" ||
        (allowed && edit.cell.row === 1)) &&
      edit.cell.sheetId === "sales" &&
      edit.cell.column === 2 &&
      edit.cell.row >= 1 &&
      edit.cell.row <= 4 &&
      typeof edit.value === "number" &&
      Number.isInteger(edit.value) &&
      edit.value >= 0 &&
      edit.value <= 9999,
  );
  const assistant = { participant: "Sales assistant", session: "agent" },
    agent = createReplica(room, assistant, authority.snapshot());
  const listeners = new Set<() => void>();
  const peers = new Set<(message: PresenceMessage, revision: number) => void>();
  let paused = false,
    queue: EditReceipt[] = [],
    last: EditReceipt | undefined;
  function join(participant: string) {
    const actor = { participant, session: "local-" + participant };
    const replica = createReplica(room, actor, authority.snapshot());
    const presence = connectPresence(
      {
        connect() {},
        disconnect() {},
        send(message) {
          for (const receive of peers)
            receive(message, replica.snapshot().revision);
        },
        subscribe(receive) {
          function packet(m: PresenceMessage, revision: number) {
            receive(
              revision === replica.snapshot().revision
                ? m
                : { ...m, selection: null },
            );
          }
          peers.add(packet);
          return () => {
            peers.delete(packet);
          };
        },
      },
      actor,
      (s) => "sheetId" in s && s.sheetId === "sales",
    );
    return {
      actor,
      replica,
      presence,
      report: salesReport(replica.snapshot()),
      selected: 1,
      reason: "",
      draft: undefined as
        { base: Workbook; row: number; text: string } | undefined,
    };
  }
  const clients = ["Sam", "Jo"].map(join);
  function announce() {
    for (const client of clients) {
      const point = units(client.selected);
      client.presence.publish({
        sheetId: "sales",
        anchor: point,
        extent: point,
      });
    }
  }
  function endGuest() {
    if (guest && !guest.closed)
      guest.postMessage({ session, ended: true }, location.origin);
  }
  function respond(receipt?: EditReceipt) {
    if (guest && !guest.closed)
      guest.postMessage(
        { session, checkpoint: authority.snapshot(), receipt },
        location.origin,
      );
  }
  function request(
    e: MessageEvent<{ kind: string; session: string; edit?: SharedEdit }>,
  ) {
    if (
      !guest ||
      e.source !== guest ||
      e.origin !== location.origin ||
      e.data?.kind !== "dattam-sales" ||
      e.data.session !== session
    )
      return;
    if (!e.data.edit) {
      respond();
      return;
    }
    try {
      queue.push(authority.submit(guestActor(session), e.data.edit));
      if (!paused) flush();
      else refresh();
    } catch {
      respond();
    }
  }
  function deliver(receipt: EditReceipt) {
    if (receipt.status === "accepted" || receipt.edit.actor.session === session)
      respond(receipt);
    for (const client of clients) {
      const own = client.actor.session === receipt.edit.actor.session;
      if (receipt.status !== "accepted" && !own) continue;
      let result = client.replica.receive(receipt);
      if (result === "gap") {
        client.replica.sync(authority.snapshot());
        result = client.replica.receive(receipt);
      }
      if (own && result !== "duplicate")
        client.reason = result === "applied" ? "" : result;
    }
    last = receipt;
  }
  function snapshot() {
    return {
      allowed,
      notice,
      proposal: review?.label,
      blocked,
      paused,
      count: queue.length,
      dirty: authority.dirty(),
      last,
      clients: clients.map((c) => ({
        report: c.report,
        name: c.actor.participant,
        selected: c.selected,
        presence: c.presence,
        book: c.replica.snapshot(),
        pending: c.replica.pending(),
        draft: c.draft,
        reason: c.reason,
      })),
    };
  }
  let state = snapshot();
  function refresh() {
    state = snapshot();
    for (const f of listeners) f();
  }
  function flush(reverse = false) {
    if (reverse) queue.reverse();
    for (const receipt of queue) deliver(receipt);
    queue = [];
    announce();
    refresh();
  }
  function submit(index: number, edit?: SharedEdit) {
    if (edit) queue.push(authority.submit(clients[index].actor, edit));
    if (!paused) flush();
    else refresh();
  }
  announce();
  return {
    getSnapshot: () => state,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    previewAgent(value: number) {
      review = undefined;
      try {
        review = correction(
          authority.snapshot().workbook,
          value,
          () => allowed,
          () => policyVersion,
        );
        notice = "";
      } catch (e) {
        notice = (e as Error).message;
      }
      refresh();
    },
    toggleAgent() {
      allowed = !allowed;
      policyVersion++;
      refresh();
    },
    acceptAgent() {
      if (!review) return;
      const plan = review;
      review = undefined;
      try {
        const checkpoint = authority.snapshot();
        const value = plan.approve(checkpoint.workbook);
        agent.sync(checkpoint);
        const receipt = authority.submit(
          assistant,
          agent.propose(units(1), value),
        );
        agent.receive(receipt);
        if (receipt.status !== "accepted") {
          agent.resolve("theirs");
          throw Error("Agent change rejected");
        }
        notice = "Accepted revision " + receipt.revision + ". Refresh reports.";
        queue.push(receipt);
        if (!paused) flush();
      } catch (e) {
        notice = (e as Error).message;
      }
      refresh();
    },
    mismatch() {
      try {
        createReplica(
          { ...room, engine: "different" },
          assistant,
          authority.snapshot(),
        );
        return "Unexpected join";
      } catch (e) {
        return (e as Error).message;
      }
    },
    refreshReports() {
      for (const c of clients) c.report = salesReport(c.replica.snapshot());
      refresh();
    },
    exportReport() {
      const { workbook } = authority.snapshot();
      const pivot = clients[0].report.pivot;
      if (
        queue.length ||
        clients.some(
          (c) =>
            c.replica.pending() ||
            c.draft ||
            c.replica.snapshot().revision !== workbook.revision ||
            c.report.pivot.revision !== workbook.revision ||
            c.report.pivot.total.value !== pivot.total.value ||
            c.report.first !== clients[0].report.first,
        )
      )
        throw Error("Finish edits, deliver updates and refresh both reports.");
      return { workbook, pivot };
    },
    openGuest() {
      if (guest && !guest.closed) {
        guest.focus();
        return;
      }
      session = Array.from(crypto.getRandomValues(new Uint32Array(4))).join(
        "-",
      );
      guest = window.open(location.pathname + "?guest=" + session, "_blank");
      window.addEventListener("message", request);
      window.addEventListener("pagehide", endGuest);
    },
    block() {
      blocked = !blocked;
      refresh();
    },
    toggle() {
      paused = !paused;
      if (!paused) flush();
      else refresh();
    },
    reverse: () => flush(true),
    repeat() {
      if (last) deliver(last);
      refresh();
    },
    select(i: number, row: number) {
      const c = clients[i];
      if (c.draft) return;
      c.selected = row;
      announce();
      refresh();
    },
    begin(i: number, row: number) {
      const c = clients[i];
      if (c.replica.pending() || c.draft) return;
      const base = c.replica.snapshot();
      c.selected = row;
      c.draft = { base, row, text: String(amount(base, row)) };
      announce();
      refresh();
    },
    change(i: number, text: string) {
      const c = clients[i];
      if (c.draft) c.draft = { ...c.draft, text };
      refresh();
    },
    cancel(i: number) {
      clients[i].draft = undefined;
      clients[i].reason = "";
      refresh();
    },
    commit(i: number) {
      const c = clients[i],
        d = c.draft;
      if (!d) return;
      const value = Number(d.text);
      if (
        !d.text.trim() ||
        !Number.isInteger(value) ||
        value < 0 ||
        value > 9999
      ) {
        c.reason = "Enter whole units from 0 to 9999";
        refresh();
        return;
      }
      c.draft = undefined;
      c.reason = "";
      submit(
        i,
        value === amount(d.base, d.row)
          ? undefined
          : c.replica.propose(units(d.row), value, d.base),
      );
    },
    resolve(i: number, choice: "mine" | "theirs") {
      const c = clients[i];
      c.reason = "";
      submit(i, c.replica.resolve(choice));
    },
    dispose() {
      if (guest) {
        endGuest();
        window.removeEventListener("message", request);
        window.removeEventListener("pagehide", endGuest);
      }
      listeners.clear();
      for (const c of clients) c.presence.dispose();
    },
  };
}
export type SharedRoom = ReturnType<typeof sharedRoom>;
