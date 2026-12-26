import { expect, it } from "vitest";
import { sharedRoom } from "./shared-room";
it("keeps an active draft through a remote write, conflicts on save, and clears validation on cancel", () => {
  const m = sharedRoom();
  try {
    m.begin(1, 1);
    m.change(1, "8");
    m.begin(0, 1);
    m.change(0, "5");
    m.commit(0);
    expect(m.getSnapshot().clients[1].draft?.text).toBe("8");
    m.commit(1);
    expect(m.getSnapshot().clients[1].reason).toBe("conflict");
    m.resolve(1, "theirs");
    m.begin(0, 1);
    m.change(0, "-1");
    m.commit(0);
    m.cancel(0);
    expect(m.getSnapshot().clients[0].reason).toBe("");
  } finally {
    m.dispose();
  }
});
import { replay } from "./guest-session";
it("replays a delayed stream with duplicates and checks a stale proposal", () => {
  expect(replay()).toContain("100 duplicates · 1 conflict");
});
