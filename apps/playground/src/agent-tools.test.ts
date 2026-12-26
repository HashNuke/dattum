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
