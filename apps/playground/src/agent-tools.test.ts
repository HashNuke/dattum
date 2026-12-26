import { it, expect } from "vitest";
import { queryWorkload, salesTools } from "./agent-tools";
it("replays first, repeat and edited totals over a matched scan", async () => {
  const report = await queryWorkload(200, new AbortController().signal);
  expect(report.scenario).toBe("query.group");
  expect(
    report.runs.map((r) => [
      r.scanned,
      r.output,
      r.revision,
      r.east,
      r.truncated,
    ]),
  ).toEqual([
    [200, 2, 0, 750, false],
    [200, 2, 0, 750, false],
    [200, 2, 1, 759, false],
  ]);
  const stop = new AbortController();
  stop.abort();
  await expect(queryWorkload(50000, stop.signal)).rejects.toThrow("cancelled");
});
it("invalidates old pages and results after scope changes or edits", async () => {
  const p = salesTools();
  await p.run("group");
  expect(p.getSnapshot().lines).toEqual(["West · 25.50", "East · 15.00"]);
  await p.run("read");
  expect(p.getSnapshot().more).toBe(true);
  p.restrict(true);
  expect(p.getSnapshot().lines).toEqual([]);
  await p.run("next");
  expect(p.getSnapshot().lines).toEqual(["stale_cursor"]);
  await p.run("group");
  expect(p.getSnapshot().lines).toEqual(["East · 15.00"]);
  p.editor.apply(0, [{ sheetId: "sales", row: 1, column: 4, value: 18 }]);
  expect(p.getSnapshot().lines).toEqual([]);
  await p.run("group");
  expect(p.getSnapshot().lines).toEqual(["East · 24.00"]);
  await p.run("price");
  expect(p.getSnapshot().lines).toEqual(["permission_denied"]);
  p.dispose();
});
it("continues filtered detail pages with the original predicate", async () => {
  const p = salesTools();
  p.editor.apply(0, [{ sheetId: "sales", row: 1, column: 0, value: "West" }]);
  await p.run("detail");
  expect(p.getSnapshot().more).toBe(true);
  await p.run("next");
  expect(p.getSnapshot().lines).toEqual(["Row 5 · West · Coffee · 12"]);
  p.dispose();
});
it("handles rejection, competing edits, revoked approvals, retry, undo and stock typing", () => {
  const p = salesTools();
  const state = p.getSnapshot;
  p.propose();
  expect(state().review).toEqual(["C2 · 2 → 4", "E2 · 9 → 18"]);
  p.reject();
  expect(state().outcome).toBe("Rejected");
  p.propose();
  p.compete();
  p.approve();
  expect(state().outcome).toBe("conflict");
  p.propose();
  p.allow(false);
  p.approve();
  expect(state().outcome).toBe("permission_denied");
  p.allow(true);
  p.propose();
  p.approve();
  expect(state().outcome).toBe("accepted");
  expect(state().revision).toBe(2);
  p.editor.undo();
  expect(state().revision).toBe(3);
  p.stock("12");
  expect(state().outcome).toBe("validation_failed");
  p.stock(12);
  expect(state().review).toEqual(["p1 stock · 10 → 12"]);
  p.approve();
  expect(state().stock).toBe(12);
  p.dispose();
});
it("does not offer to undo a human edit after an unchanged correction", () => {
  const p = salesTools();
  p.editor.apply(0, [
    { sheetId: "sales", row: 1, column: 2, value: 4 },
    { sheetId: "sales", row: 1, column: 4, value: 18 },
  ]);
  p.propose();
  p.approve();
  expect(p.getSnapshot().canUndo).toBe(false);
  p.dispose();
});
it("handles an incompatible human change to the competing cell", () => {
  const p = salesTools();
  p.editor.apply(0, [
    { sheetId: "sales", row: 1, column: 4, value: undefined },
  ]);
  p.editor.apply(1, [{ sheetId: "sales", row: 1, column: 4, value: "text" }]);
  p.compete();
  expect(p.getSnapshot().outcome).toBe("Amount must be numeric");
  p.dispose();
});
