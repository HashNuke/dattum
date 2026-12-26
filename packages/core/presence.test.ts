import { it, expect, vi, afterEach } from "vitest";
import { connectPresence, type PresenceMessage } from "./src/index.js";
const me = { participant: "Jo", session: "j1" };
const range = {
  sheetId: "s",
  anchor: { row: 1, column: 0 },
  extent: { row: 2, column: 3 },
};
const peer = {
  participant: "Ari",
  session: "a1",
  sequence: 2,
  selection: range,
};
function setup() {
  vi.useFakeTimers();
  let receive!: (message: PresenceMessage) => void;
  const stop = vi.fn();
  const adapter = {
    connect: vi.fn(),
    disconnect: vi.fn(),
    subscribe: vi.fn((listener: typeof receive) => {
      receive = listener;
      return stop;
    }),
    send: vi.fn(),
  };
  const session = connectPresence(
    adapter,
    me,
    (selection) =>
      "sheetId" in selection
        ? selection.sheetId === "s"
        : !selection.fields.includes("secret"),
    3000,
  );
  return { adapter, receive, stop, session };
}
afterEach(() => vi.useRealTimers());
it("drops stale, echoed and unauthorized selections, expires idle peers and keeps watermarks", () => {
  const { session, receive } = setup();
  const notify = vi.fn();
  session.subscribe(notify);
  receive(peer);
  receive({ ...peer, sequence: 1, selection: null });
  receive({ ...peer, ...me });
  expect(session.getSnapshot()).toEqual([peer]);
  expect(notify).toHaveBeenCalledTimes(1);
  vi.advanceTimersByTime(3000);
  receive(peer);
  expect(session.getSnapshot()).toEqual([]);
  receive({
    ...peer,
    sequence: 3,
    selection: { ids: ["b", "a"], fields: ["stock"] },
  });
  expect(session.getSnapshot()).toHaveLength(1);
  receive({
    ...peer,
    sequence: 4,
    selection: { ids: ["b"], fields: ["secret"] },
  });
  expect(session.getSnapshot()).toHaveLength(0);
  session.dispose();
});
it("sends only allowed selection data, heartbeats, and releases a session exactly once", () => {
  const { session, adapter, stop, receive } = setup();
  expect(adapter.connect).toHaveBeenCalledOnce();
  session.publish({ ...range, draft: "unsaved" });
  vi.advanceTimersByTime(1000);
  expect(adapter.send).toHaveBeenLastCalledWith({
    ...me,
    sequence: 2,
    selection: range,
  });
  session.publish({ ids: ["x"], fields: ["secret"] });
  expect(adapter.send).toHaveBeenLastCalledWith({
    ...me,
    sequence: 3,
    selection: null,
  });
  session.dispose();
  session.dispose();
  expect(stop).toHaveBeenCalledOnce();
  expect(adapter.disconnect).toHaveBeenCalledOnce();
  receive(peer);
  vi.advanceTimersByTime(10000);
  expect(session.getSnapshot()).toEqual([]);
  expect(vi.getTimerCount()).toBe(0);
});
it("copies wire data and rejects malformed coordinates", () => {
  const { session, receive } = setup();
  const ids = ["b"];
  receive({ ...peer, selection: { ids, fields: ["stock"] } });
  ids.push("c");
  expect(session.getSnapshot()[0].selection).toEqual({
    ids: ["b"],
    fields: ["stock"],
  });
  receive({
    ...peer,
    session: "other",
    selection: { ...range, anchor: { row: -1, column: 0 } },
  });
  expect(session.getSnapshot()).toHaveLength(1);
  session.dispose();
});
it.each([
  async () => false,
  async () => {
    throw Error("denied");
  },
  () => {
    throw Error("denied");
  },
])(
  "fails closed for invalid policies on inbound updates and heartbeats",
  (policy) => {
    vi.useFakeTimers();
    let receive!: (message: PresenceMessage) => void;
    const send = vi.fn();
    let valid = true;
    const session = connectPresence(
      {
        send,
        subscribe(fn) {
          receive = fn;
          return () => {};
        },
        connect() {},
        disconnect() {},
      },
      me,
      () => valid || (policy() as unknown as boolean),
      3000,
    );
    session.publish(range);
    receive(peer);
    valid = false;
    receive({ ...peer, sequence: 3 });
    expect(session.getSnapshot()).toEqual([]);
    vi.advanceTimersByTime(1000);
    expect(send).toHaveBeenLastCalledWith({
      ...me,
      sequence: 2,
      selection: null,
    });
    session.dispose();
  },
);
