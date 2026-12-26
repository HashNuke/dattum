import { it, expect } from "vitest";
import {
  createWorkbookAuthority,
  createReplica,
  createWorkbook,
} from "./src/index.js";
const room = {
  version: 1,
  document: "store",
  epoch: "epoch",
  engine: "one",
} as const;
const me = { participant: "Sam", session: "s" };
const other = { participant: "Jo", session: "j" };
const cell = { sheetId: "s", column: 0, row: 0 };
const book = createWorkbook([{ id: "s", name: "Sales" }]);
function setup() {
  const host = createWorkbookAuthority(room, book, () => true);
  const a = createReplica(room, me, host.snapshot()),
    b = createReplica(room, other, host.snapshot());
  return { host, a, b };
}
it("reloads after a lost response and retries without duplicating a write", () => {
  const { host, a } = setup();
  const first = a.propose(cell, "");
  const saved = JSON.parse(JSON.stringify(a.save()));
  host.submit(me, first);
  const loaded = createReplica(room, me, host.snapshot(), saved);
  expect(loaded.receive(host.submit(me, loaded.pending()!))).toBe("duplicate");
  expect(loaded.pending()).toBeUndefined();
  expect(host.submit(me, loaded.propose(cell, null)).revision).toBe(2);
  expect(() => createReplica(room, other, host.snapshot(), saved)).toThrow();
});
it("preserves offline blank intent through a policy denial and explicit retry", () => {
  let allow = false;
  const host = createWorkbookAuthority(room, book, () => allow);
  const a = createReplica(room, me, host.snapshot());
  a.propose(cell, false);
  const restored = createReplica(
    room,
    me,
    host.snapshot(),
    structuredClone(a.save()),
  );
  expect(restored.receive(host.submit(me, restored.pending()!))).toBe("denied");
  expect(restored.pending()?.value).toBe(false);
  allow = true;
  expect(host.submit(me, restored.resolve("mine")!).status).toBe("accepted");
});
it("undoes only my latest acknowledged edit and keeps unrelated changes", () => {
  const { a, b, host } = setup();
  const first = host.submit(me, a.propose(cell, 3));
  a.receive(first);
  b.receive(first);
  expect(() => b.undo()).toThrow();
  const second = host.submit(other, b.propose({ ...cell, column: 1 }, 5));
  a.receive(second);
  const undo = host.submit(me, a.undo());
  expect(undo.edit.value).toBe(null);
  expect(undo.status).toBe("accepted");
  a.receive(undo);
  expect(() => a.undo()).toThrow();
  expect(host.dirty()).toBe(1);
});
it("blocks undo after an intervening same-cell change even when its value comes back", () => {
  const { a, b, host } = setup();
  const first = host.submit(me, a.propose(cell, 3));
  a.receive(first);
  b.receive(first);
  for (const n of [4, 3]) {
    const next = host.submit(other, b.propose(cell, n));
    b.receive(next);
    a.receive(next);
  }
  expect(host.submit(me, a.undo()).status).toBe("conflict");
});
