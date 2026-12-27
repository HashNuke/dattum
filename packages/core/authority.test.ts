import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookAuthority,
  createReplica,
  readStoredCell,
} from "./src/index.js";
const room = {
  version: 1,
  document: "work",
  epoch: "one",
  engine: "dattum-1",
} as const;
const me = { participant: "Sam", session: "desktop" };
const peer = { participant: "Jo", session: "mobile" };
const cell = { sheetId: "s", row: 0, column: 0 };
const book = createWorkbook([
  {
    id: "s",
    name: "Sales",
    cells: [
      { ...cell, value: 1 },
      { row: 0, column: 1, value: { formula: "A1*2" } },
    ],
  },
]);
function setup() {
  const host = createWorkbookAuthority(
    room,
    book,
    (who) => who.participant !== "deny",
  );
  const a = createReplica(room, me, host.snapshot()),
    b = createReplica(room, peer, host.snapshot());
  return { host, a, b };
}
it.each(["hidden", "veryHidden"] as const)(
  "refuses %s worksheets at room creation, join and recovery without losing a proposal",
  (visibility) => {
    const { host, a } = setup();
    const initial = a.snapshot();
    const pending = a.propose(cell, 2);
    const withHidden = createWorkbook([
      { id: "s", name: "Sales" },
      { id: "other", name: "Other", visibility },
    ]);
    for (const workbook of [withHidden, structuredClone(withHidden)]) {
      expect(() =>
        createWorkbookAuthority(room, workbook, () => true),
      ).toThrow();
      expect(() => createReplica(room, me, { room, workbook })).toThrow();
      expect(() => a.sync({ room, workbook })).toThrow();
      expect(a.snapshot()).toBe(initial);
      expect(a.pending()).toBe(pending);
    }
    a.receive(host.submit(me, pending));
    expect(readStoredCell(a.snapshot().sheets[0], cell)).toBe(2);
  },
);
it("keeps local drafts separate, never reapplies duplicates and resyncs after missed delivery", () => {
  const { host, a, b } = setup();
  const op = a.propose(cell, 2);
  expect(a.snapshot().revision).toBe(0);
  const first = host.submit(me, op);
  expect(host.submit(me, structuredClone(op))).toEqual(first);
  expect(() => host.submit(me, { ...op, value: 5 })).toThrow();
  a.receive(first);
  const second = host.submit(me, a.propose(cell, 3));
  expect(b.receive(second)).toBe("gap");
  b.sync(host.snapshot());
  expect(b.receive(first)).toBe("duplicate");
  expect(readStoredCell(b.snapshot().sheets[0], cell)).toBe(3);
  expect(b.snapshot()).toEqual(host.snapshot().workbook);
});
it("checks handshake, typed values, actor and formula protection", () => {
  const { host, a } = setup();
  expect(() =>
    createReplica({ ...room, engine: "other" }, me, host.snapshot()),
  ).toThrow();
  expect(() => a.propose({ ...cell, column: 1 }, 2)).toThrow();
  const op = a.propose(cell, 2);
  expect(() => host.submit(peer, op)).toThrow();
  expect(() => host.submit(me, { ...op, value: NaN })).toThrow();
  expect(host.submit(me, { ...op, expected: "1" }).status).toBe("conflict");
  expect(host.snapshot().workbook.revision).toBe(0);
});
it("preserves competing edits after rejection and applies a fresh explicit resolution", () => {
  const { host, a, b } = setup();
  const local = b.propose(cell, 9);
  const remote = host.submit(me, a.propose(cell, 4));
  b.receive(remote);
  const conflict = host.submit(peer, local);
  expect(conflict.status).toBe("conflict");
  b.receive(conflict);
  expect(b.pending()?.value).toBe(9);
  const retry = b.resolve("mine")!;
  expect(retry.expected).toBe(4);
  b.receive(host.submit(peer, retry));
  expect(b.pending()).toBeUndefined();
  expect(b.snapshot().revision).toBe(2);
});
it("checks actual policy and protects against nested authority writes", () => {
  const { a } = setup(),
    op = a.propose(cell, 2);
  const deny = createWorkbookAuthority(room, book, () => false);
  expect(deny.submit(me, op).status).toBe("denied");
  const guarded = createWorkbookAuthority(room, book, () => {
    expect(() => guarded.submit(me, op)).toThrow(/busy/);
    return true;
  });
  expect(guarded.submit(me, op).status).toBe("accepted");
});
it("refuses expired retries and ignores old revisions after recovery", () => {
  const { a, host } = setup();
  const first = a.propose(cell, 2);
  a.receive(host.submit(me, first));
  for (let i = 3; i < 140; i++) a.receive(host.submit(me, a.propose(cell, i)));
  expect(host.submit(me, first).status).toBe("expired");
  expect(() => a.sync({ room, workbook: book })).toThrow();
});
it("ties an open draft to its original base and counts only accepted edits", () => {
  const { host, a, b } = setup();
  const before = b.snapshot();
  expect(host.dirty()).toBe(0);
  b.receive(host.submit(me, a.propose(cell, 4)));
  expect(host.dirty()).toBe(1);
  const op = b.propose(cell, 5, before);
  expect(op.expected).toBe(1);
  expect(host.submit(peer, op).status).toBe("conflict");
});
it("recovers an expired lost acknowledgement without losing the intent", () => {
  const { host, a, b } = setup();
  const first = a.propose(cell, 2);
  b.receive(host.submit(me, first));
  for (let i = 3; i < 134; i++)
    b.receive(host.submit(peer, b.propose(cell, i)));
  const expired = host.submit(me, first);
  expect(expired.status).toBe("expired");
  a.sync(host.snapshot());
  a.receive(expired);
  expect(a.pending()?.value).toBe(2);
  a.resolve("theirs");
  expect(host.submit(me, a.propose(cell, 300)).status).toBe("accepted");
});
it("guards proposal construction against host reentrancy", () => {
  const { a } = setup();
  const source = {
    ...cell,
    get row() {
      expect(() => a.propose(cell, 8)).toThrow();
      return 0;
    },
  };
  expect(a.propose(source, 2).sequence).toBe(1);
});
it.each(["hidden", "veryHidden"] as const)(
  "never derives a proposal or advances sequence from a %s base",
  (visibility) => {
    const { a, host } = setup();
    const base = createWorkbook([
      {
        id: "s",
        name: "Sales",
        visibility,
        cells: [{ row: 0, column: 0, value: 1 }],
      },
      { id: "other", name: "Other" },
    ]);
    const before = a.save();
    for (const snapshot of [base, structuredClone(base)]) {
      expect(() => a.propose(cell, 2, snapshot)).toThrow();
      expect(a.pending()).toBeUndefined();
      expect(a.save()).toEqual(before);
    }
    const op = a.propose(cell, 2);
    expect(op.sequence).toBe(1);
    a.receive(host.submit(me, op));
    expect(a.snapshot()).toEqual(host.snapshot().workbook);
  },
);
